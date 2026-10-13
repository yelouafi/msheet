import {PackedCellCodec} from "../internal/packed-cell-codec";
import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { colToLetter } from "@msheet/core/cell-address";
import { SpreadsheetError } from "@msheet/core/errors";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import type { SpreadsheetTable } from "@msheet/core/types";
import { getStructuredReferenceOccurrences, replaceStructuredReferenceOccurrences, resolveStructuredReferenceBounds } from "@msheet/formula-language";
import { CellEditor, storedCellsInRange, type CellStore } from "../internal/cell-store";
import { detachData } from "../internal/detach-data";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Disjoint strips of the old body outside the new table footprint. Work is
 * constant in worksheet dimensions; traversal subsequently visits sparse cells
 * only in these strips. Using the full new footprint also excludes new totals. */
function departingStrips(body: RectBounds, next: RectBounds): [number, number, number, number][] {
  const top = Math.max(body.topLeft.row, next.topLeft.row), left = Math.max(body.topLeft.col, next.topLeft.col);
  const bottom = Math.min(body.bottomRight.row, next.bottomRight.row), right = Math.min(body.bottomRight.col, next.bottomRight.col);
  if (top > bottom || left > right) return [[body.topLeft.row, body.topLeft.col, body.bottomRight.row, body.bottomRight.col]];
  const strips: [number, number, number, number][] = [
    [body.topLeft.row, body.topLeft.col, top - 1, body.bottomRight.col],
    [bottom + 1, body.topLeft.col, body.bottomRight.row, body.bottomRight.col],
    [top, body.topLeft.col, bottom, left - 1],
    [top, right + 1, bottom, body.bottomRight.col],
  ];
  return strips.filter(([firstRow, firstCol, lastRow, lastCol]) => firstRow <= lastRow && firstCol <= lastCol);
}

/** Departing cells lose implicit table context. Keep table-wide references live
 * by naming their owner, and convert this-row references to fixed-column,
 * relative-row A1 references before the source geometry disappears. */
export function prepareReleasedTableCellReferences(previous: Immutable<SpreadsheetTable>, next: Immutable<SpreadsheetTable>,
  cells: CellStore<AuthoredCell>, budget: CalculationBudget) {
  if (previous.id !== next.id || previous.sheetId !== next.sheetId) throw new TypeError("Released cells must retain table identity and worksheet ownership.");
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  const body = getSpreadsheetTableDataBodyBounds(previous), nextBounds = normalizeBounds(next.range);
  if (!body) return editor.finish();
  const strips = departingStrips(body, nextBounds);
  if (!strips.length) return editor.finish();
  // Resolve against a detached narrow table view, never a workbook kernel.
  const tables = {[previous.id]: detachData<SpreadsheetTable>(previous)};
  for (const strip of strips) for (const [row, col, cell] of storedCellsInRange<AuthoredCell>(cells, ...strip)) {
    budget.charge("maxCellReads", 1);
    if (cell.content.kind !== "formula") continue;
    const input = cell.content.formula;
    const occurrences = getStructuredReferenceOccurrences(input);
    const formula = replaceStructuredReferenceOccurrences(input, occurrences, occurrence => {
      budget.charge("maxDependencyEdges", 1);
      const reference = occurrence.reference;
      if (occurrence.mode === "explicit" && reference.tableName?.toUpperCase() !== previous.name.toUpperCase()) return;
      if (reference.area !== "thisRow") return occurrence.mode === "implicit" ? previous.name + input.slice(occurrence.span.start, occurrence.span.end) : undefined;
      const resolved = resolveStructuredReferenceBounds(reference, {tables, currentSheetId: previous.sheetId, currentCell: {row, col}});
      if (resolved instanceof SpreadsheetError) return resolved.type;
      const {topLeft, bottomRight} = resolved.bounds;
      const start = `$${colToLetter(topLeft.col)}${topLeft.row + 1}`;
      return topLeft.row === bottomRight.row && topLeft.col === bottomRight.col ? start : `${start}:$${colToLetter(bottomRight.col)}${bottomRight.row + 1}`;
    });
    if (formula === input) continue;
    budget.charge("maxMaterializedCells", 1);
    editor.set(row, col, {...cell, content: {kind: "formula", formula}});
  }
  return editor.finish();
}
