import {normalizeBounds} from "@msheet/core/bounds";
import {coordToLabel} from "@msheet/core/cell-address";
import {ownData} from "@msheet/core/owned-data";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/** Structural availability and series defaults. Workbook execution remains the
 * authority for protection, generated ownership and data validation. */
export function getWorkbookToolbarFillReadModel(snapshot: WorkbookSessionSnapshot) {
  const single = snapshot.selection.ranges.length === 1, range = snapshot.selection.ranges[0];
  const bounds = normalizeBounds(range);
  let hasMerge = false, limitReached = false;
  if (single && !snapshot.editing) {
    try {
      const inspection = snapshot.workbook.mergeOptions(snapshot.activeSheetId, range);
      hasMerge = inspection.hasMerge;
      limitReached = Object.values(inspection.modes).some(mode => mode.code === "calculationLimit");
    }
    catch (error) {if (error instanceof CalculationLimitError) limitReached = true; else throw error;}
  }
  const available = single && !snapshot.editing && !hasMerge && !limitReached;
  const directions = (["down", "up", "left", "right"] as const).map(direction => ({direction,
    enabled: available && (direction === "down" || direction === "up"
      ? bounds.bottomRight.row > bounds.topLeft.row : bounds.bottomRight.col > bounds.topLeft.col),
    command: {kind: "session.fillSelection" as const, options: {kind: "copy" as const, direction}},
  }));
  const defaultDirection = bounds.bottomRight.row > bounds.topLeft.row ? "down" as const : "right" as const;
  const enabled = directions.some(direction => direction.enabled);
  const source = enabled ? snapshot.workbook.cell(snapshot.activeSheetId, bounds.topLeft) : undefined;
  const defaultSeriesType = source?.source?.kind === "temporal" && source.source.temporalKind !== "time" ? "date" as const
    : typeof source?.value === "string" && /\d/.test(source.input) ? "text-number" as const : "number" as const;
  const start = coordToLabel(bounds.topLeft), end = coordToLabel(bounds.bottomRight);
  return ownData({enabled, hasSingleSelectionRange: single, hasMerge, limitReached, directions,
    series: {enabled, range, rangeLabel: start === end ? start : `${start}:${end}`, defaultDirection, defaultSeriesType, step: 1,
      directionOptions: directions.map(({direction, enabled}) => ({direction, enabled})),
      seriesTypes: ["number", "date", "weekday", "month", "text-number"] as const,
      command: {kind: "session.fillSelection" as const, options: {kind: "series" as const, direction: defaultDirection, seriesType: defaultSeriesType, step: 1}}},
  });
}
