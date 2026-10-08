import {normalizeBounds} from "@msheet/core/bounds";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";

type Band = {start: number; end: number};
/** Whole-axis selections eligible for a shared dimension change, kept sparse. */
export function getWorkbookHeaderResizeReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId);
  const bands = (axis: "row" | "column") => {
    const result: Band[] = [];
    for (const range of snapshot.selection.ranges) {
      const {topLeft, bottomRight} = normalizeBounds(range);
      if (axis === "row" ? topLeft.col === 0 && bottomRight.col === sheet.columns - 1
        : topLeft.row === 0 && bottomRight.row === sheet.rows - 1) {
        const key = axis === "row" ? "row" : "col";
        result.push({start: topLeft[key], end: bottomRight[key]});
      }
    }
    result.sort((a, b) => a.start - b.start);
    const merged: Band[] = [];
    for (const band of result) {
      const last = merged.at(-1);
      if (last && band.start <= last.end + 1) last.end = Math.max(last.end, band.end);
      else merged.push({...band});
    }
    return merged;
  };
  return ownData({row: bands("row"), column: bands("column")});
}

export type WorkbookHeaderAutoFitResolver = (input: {
  readonly workbook: WorkbookSessionSnapshot["workbook"];
  readonly sheetId: string;
  readonly axis: "row" | "column";
  readonly bands: readonly Readonly<Band>[];
  readonly isCanceled: () => boolean;
}) => Promise<readonly {readonly index: number; readonly size: number}[]>;
