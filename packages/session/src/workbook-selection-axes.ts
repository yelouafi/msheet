import {axisSpans} from "@msheet/workbook-runtime";
import {WHOLE_AXIS_END} from "@msheet/core/cell-address";
import type {Immutable} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import type {CellRange, SelectionRange} from "@msheet/core/types";

/** Whole-axis intent is authoritative per area, independently of grid size. */
export function getWholeAxisSelection(areas: readonly SelectionRange[]) {
  return {
    rows: areas.length > 0 && areas.every(area => axisSpans(area.whole).cols),
    columns: areas.length > 0 && areas.every(area => axisSpans(area.whole).rows),
  };
}

/** Encode each area's intent only at the runtime command boundary. */
export function toWholeAxisCommandRanges(areas: readonly SelectionRange[]) {
  return areas.map(area => {
    const {topLeft, bottomRight} = normalizeBounds(area), spans = axisSpans(area.whole);
    return {start: {...topLeft}, end: {
      row: spans.rows ? WHOLE_AXIS_END.row : bottomRight.row,
      col: spans.cols ? WHOLE_AXIS_END.col : bottomRight.col,
    }};
  });
}

/** Project session intent out of finite runtime commands and snapshot reads. */
export function toRuntimeCellRange(range: Immutable<CellRange>): CellRange {
  return {start: {...range.start}, end: {...range.end}};
}
