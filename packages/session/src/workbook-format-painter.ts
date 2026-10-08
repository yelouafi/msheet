import {ownData} from "@msheet/core/owned-data";
import {coordToLabel} from "@msheet/core/cell-address";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export function getWorkbookFormatPainterReadModel(snapshot: WorkbookSessionSnapshot) {
  const source = snapshot.formatPainter, start = source ? coordToLabel(source.range.start) : "", end = source ? coordToLabel(source.range.end) : "";
  return ownData({active: source !== null, enabled: snapshot.editing === null,
    sourceRangeLabel: start === end ? start : `${start}:${end}`});
}
