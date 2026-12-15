import {getCellTemporalKind} from "@msheet/formula";
import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import {coordToLabel} from "@msheet/core/cell-address";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookFillDisabledReason = "editing" | "multipleRanges" | "mergedCells" | "calculationLimit" | "singleCell" | "singleRow" | "singleColumn";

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
  const multipleRows = bounds.bottomRight.row > bounds.topLeft.row, multipleColumns = bounds.bottomRight.col > bounds.topLeft.col;
  // Why each direction is unavailable, in priority order; a direction is enabled exactly when it has no reason.
  const reason = (vertical: boolean): WorkbookFillDisabledReason | null => snapshot.editing ? "editing" : !single ? "multipleRanges"
    : hasMerge ? "mergedCells" : limitReached ? "calculationLimit" : !multipleRows && !multipleColumns ? "singleCell"
      : vertical ? multipleRows ? null : "singleRow" : multipleColumns ? null : "singleColumn";
  const directions = (["down", "up", "left", "right"] as const).map(direction => {
    const disabledReason = reason(direction === "down" || direction === "up");
    return {direction, enabled: disabledReason === null, disabledReason,
      command: {kind: "session.fillSelection" as const, options: {kind: "copy" as const, direction}}};
  });
  // Excel's Series dialog fills by rows unless the selection is taller than wide (probe, Excel 16.114 Mac, 2026-10-22:
  // 3x5 and 3x3 by rows, 6x1 by columns). The step stays 1: Excel infers it only under Trend, which this dialog lacks.
  const defaultDirection = bounds.bottomRight.row - bounds.topLeft.row > bounds.bottomRight.col - bounds.topLeft.col ? "down" as const : "right" as const;
  const enabled = directions.some(direction => direction.enabled);
  // Series is unavailable only when every direction is, and then all four share one selection-wide reason (editing,
  // multipleRanges, mergedCells, calculationLimit or singleCell): a row or column alone leaves the other axis enabled.
  const seriesDisabledReason = enabled ? null : directions[0]!.disabledReason;
  if (!enabled && directions.some(direction => direction.disabledReason !== seriesDisabledReason))
    throw new Error("Fill directions disagree on why the selection cannot be filled.");
  const source = enabled ? snapshot.workbook.cell(snapshot.activeSheetId, bounds.topLeft) : undefined;
  const temporalKind = getCellTemporalKind(source && {value: source.value,
    format: snapshot.workbook.format(snapshot.activeSheetId, bounds.topLeft).format});
  const defaultSeriesType = temporalKind && temporalKind !== "time" ? "date" as const
    : typeof source?.value === "string" && /\d/.test(source.input) ? "text-number" as const : "number" as const;
  const start = coordToLabel(bounds.topLeft), end = coordToLabel(bounds.bottomRight);
  return ownData({enabled, hasSingleSelectionRange: single, hasMerge, limitReached, directions,
    series: {enabled, disabledReason: seriesDisabledReason, range, rangeLabel: start === end ? start : `${start}:${end}`, defaultDirection, defaultSeriesType, step: 1,
      directionOptions: directions.map(({direction, enabled}) => ({direction, enabled})),
      seriesTypes: ["number", "date", "weekday", "month", "text-number"] as const,
      command: {kind: "session.fillSelection" as const, options: {kind: "series" as const, direction: defaultDirection, seriesType: defaultSeriesType, step: 1}}},
  });
}
