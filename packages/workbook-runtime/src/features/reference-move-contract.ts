import type {AuthoredCell, PivotSource} from "../model/workbook";
import type {SheetObject} from "../model/chart";
import {ownData, type Immutable} from "../internal/owned-data";

export const REFERENCE_MOVE_CELL_FIELD_POLICY = ownData({
  content: "formula-reference", hyperlink: "range-hyperlink-reference",
  format: "none", note: "none", commentThread: "none",
} as const satisfies Record<keyof AuthoredCell, "formula-reference" | "range-hyperlink-reference" | "none">);

export const REFERENCE_MOVE_PIVOT_SOURCE_KIND_POLICY = ownData({
  range: "range-reference", table: "stable-table-id", region: "header-and-data-references",
} as const satisfies Record<PivotSource["kind"], "range-reference" | "stable-table-id" | "header-and-data-references">);
export const REFERENCE_MOVE_SHEET_OBJECT_KIND_POLICY = ownData({
  chart: "chart-references", slicer: "stable-pivot-ids", image: "none",
} as const satisfies Record<SheetObject["kind"], "chart-references" | "stable-pivot-ids" | "none">);

type ReferenceCellField = {[Field in keyof AuthoredCell]-?:
  typeof REFERENCE_MOVE_CELL_FIELD_POLICY[Field] extends "none" ? never : Field}[keyof AuthoredCell];
/** Mandatory entries force the move participant to supply every reference field,
 * even when an optional reference is absent on the particular source cell. */
export type ReferenceMoveCellFields = {readonly [Field in ReferenceCellField]-?: Immutable<AuthoredCell[Field]>};
