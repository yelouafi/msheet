import { isCellCoordinate, MAX_ROWS, MAX_COLS } from "@msheet/core/cell-address";
import { doBoundsIntersect, normalizeBounds } from "@msheet/core/bounds";
import type { CellCoord } from "@msheet/core/types";
import { createPivotGeneratedRegion, type PivotTabularLayout } from "@msheet/pivot";
import { CellEditor, equalStoredCells } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { GeneratedCell, GeneratedSheet } from "../model/generated-sheet";
import type { StoredDomain } from "../model/value";

interface PivotProjectionInput {
  readonly id: string;
  readonly sheetId: string;
  readonly anchor: Immutable<CellCoord>;
  readonly layout: Immutable<StoredDomain<PivotTabularLayout>>;
}

/** Materialize only generated layout entries, retaining the complete occupied
 * rectangles separately. Blank layout gaps still belong to the Pivot. */
export function preparePivotProjection(
  pivots: readonly PivotProjectionInput[],
  previous: Readonly<Record<string, Immutable<GeneratedSheet>>>,
  budget: CalculationBudget,
): Readonly<Record<string, Immutable<GeneratedSheet>>> {
  const sheets = new Map<string, {editor: CellEditor<GeneratedCell>; regions: GeneratedSheet["regions"][number][]}>();
  for (const pivot of pivots) {
    const {width, height, cells} = pivot.layout;
    if (![pivot.anchor.row, pivot.anchor.col, width, height].every(n => Number.isSafeInteger(n) && n >= 0)
      || !isCellCoordinate(pivot.anchor.row, pivot.anchor.col) || pivot.anchor.row + height > MAX_ROWS || pivot.anchor.col + width > MAX_COLS) throw new TypeError("Invalid Pivot projection extent.");
    if (!width || !height) {
      if (cells.length) throw new TypeError("Empty Pivot projection contains cells.");
      continue;
    }
    const sheet = sheets.get(pivot.sheetId) ?? {editor: new CellEditor<GeneratedCell>(null), regions: []};
    sheets.set(pivot.sheetId, sheet);
    const region = createPivotGeneratedRegion(pivot.sheetId, pivot.anchor, pivot.layout);
    const bounds = normalizeBounds(region.range);
    if (sheet.regions.some(other => doBoundsIntersect(bounds, normalizeBounds(other.range)))) throw new TypeError("Pivot projections overlap.");
    sheet.regions.push(region);
    budget.charge("maxMaterializedCells", cells.length);
    for (const cell of cells) {
      const {row, col} = cell.offset;
      if (!Number.isSafeInteger(row) || row < 0 || row >= height || !Number.isSafeInteger(col) || col < 0 || col >= width) throw new TypeError("Pivot layout cell is outside its extent.");
      const r = pivot.anchor.row + row, c = pivot.anchor.col + col;
      if (sheet.editor.read(r, c).present) throw new TypeError("Pivot layout has duplicate offsets.");
      sheet.editor.set(r, c, {pivotId: pivot.id, value: cell.value,
        ...(cell.displayFormat === undefined ? {} : {displayFormat: cell.displayFormat}),
        ...(cell.indentLevel === undefined ? {} : {indentLevel: cell.indentLevel}), ...(cell.source === undefined ? {} : {source: cell.source})});
    }
  }
  return ownData(Object.fromEntries([...sheets].map(([id, sheet]) => {
    const result = ownData({cells: sheet.editor.finish().cells, regions: sheet.regions});
    const before = previous[id];
    return [id, before && equalData(before.regions, result.regions)
      && equalStoredCells<GeneratedCell>(before.cells, result.cells, equalData) ? before : result];
  })));
}
