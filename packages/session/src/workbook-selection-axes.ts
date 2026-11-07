import {WHOLE_AXIS_END} from "@msheet/core/cell-address";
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

/** Encode each area's whole-axis intent independently for format/all clears. */
export function toWholeAxisCommandRanges(areas: readonly BoundsLike[], sheet: {readonly rows: number; readonly columns: number}) {
  return areas.map(area => {
    const {topLeft, bottomRight} = normalizeBounds(area);
    return {start: {...topLeft}, end: {
      row: topLeft.row === 0 && bottomRight.row === sheet.rows - 1 ? WHOLE_AXIS_END.row : bottomRight.row,
      col: topLeft.col === 0 && bottomRight.col === sheet.columns - 1 ? WHOLE_AXIS_END.col : bottomRight.col,
    }};
  });
}
