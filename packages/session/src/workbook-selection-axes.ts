import {normalizeBounds, type BoundsLike} from "@msheet/core/bounds";

/** Which whole axes every selected area spans: `rows` when each area covers every column (whole rows), `columns`
 * when each covers every row (whole columns). A select-all is both; an empty list is neither. */
export function getWholeAxisSelection(areas: readonly BoundsLike[], sheet: {readonly rows: number; readonly columns: number}) {
  const bounds = areas.map(normalizeBounds), any = bounds.length > 0;
  return {
    rows: any && bounds.every(area => area.topLeft.col === 0 && area.bottomRight.col === sheet.columns - 1),
    columns: any && bounds.every(area => area.topLeft.row === 0 && area.bottomRight.row === sheet.rows - 1),
  };
}
