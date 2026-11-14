import {getCellTemporalKind} from "@msheet/formula";
import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import {coordToLabel} from "@msheet/core/cell-address";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/** Structural availability and series defaults. Workbook execution remains the
 * authority for protection, generated ownership and data validation. */
export function getWorkbookToolbarFillReadModel(snapshot: WorkbookSessionSnapshot) {
  const single = snapshot.selection.ranges.length === 1, range = snapshot.selection.ranges[0];
  const bounds = normalizeBounds(range);
  let hasMerge = false, limitReached = false;
  if (single && !snapshot.editing) {
    // Fill needs existing merge intersections, not plans for three unrelated
    // merge commands (which materialize covered cells across the selection).
    let inspected = 0;
    const merges = snapshot.workbook.sheet(snapshot.activeSheetId).merges;
    for (const key in merges) {
      if (++inspected > 10_000) {limitReached = true; break;}
      if (doBoundsIntersect(bounds, normalizeBounds(merges[key]))) {hasMerge = true; break;}
    }
  }
  const available = single && !snapshot.editing && !hasMerge && !limitReached;
  const directions = (["down", "up", "left", "right"] as const).map(direction => ({direction,
    enabled: available && (direction === "down" || direction === "up"
      ? bounds.bottomRight.row > bounds.topLeft.row : bounds.bottomRight.col > bounds.topLeft.col),
    command: {kind: "session.fillSelection" as const, options: {kind: "copy" as const, direction}},
  }));
  // Excel's Series dialog fills by rows unless the selection is taller than wide (probe, Excel 16.114 Mac, 2026-10-22:
  // 3x5 and 3x3 by rows, 6x1 by columns). The step stays 1: Excel infers it only under Trend, which this dialog lacks.
  const defaultDirection = bounds.bottomRight.row - bounds.topLeft.row > bounds.bottomRight.col - bounds.topLeft.col ? "down" as const : "right" as const;
  const enabled = directions.some(direction => direction.enabled);
  const source = enabled ? snapshot.workbook.cell(snapshot.activeSheetId, bounds.topLeft) : undefined;
  const temporalKind = getCellTemporalKind(source && {value: source.value,
    format: snapshot.workbook.format(snapshot.activeSheetId, bounds.topLeft).format});
  const defaultSeriesType = temporalKind && temporalKind !== "time" ? "date" as const
    : typeof source?.value === "string" && /\d/.test(source.input) ? "text-number" as const : "number" as const;
  const start = coordToLabel(bounds.topLeft), end = coordToLabel(bounds.bottomRight);
  return ownData({enabled, hasSingleSelectionRange: single, hasMerge, limitReached, directions,
    series: {enabled, range, rangeLabel: start === end ? start : `${start}:${end}`, defaultDirection, defaultSeriesType, step: 1,
      directionOptions: directions.map(({direction, enabled}) => ({direction, enabled})),
      seriesTypes: ["number", "date", "weekday", "month", "text-number"] as const,
      command: {kind: "session.fillSelection" as const, options: {kind: "series" as const, direction: defaultDirection, seriesType: defaultSeriesType, step: 1}}},
  });
}
