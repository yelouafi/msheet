import type {CellFormat} from "@msheet/core/types";
import {equalData} from "../internal/equal-data";
import {settleRecordFormat} from "./authored-format-base";
import {ownData, type Immutable} from "../internal/owned-data";
import type {AuthoredCell, CellContent} from "../model/workbook";

type Operation = "move" | "copy" | "fillCopy" | "fillSeries";
type Source = "preparedContent" | "source" | "destination";
type FieldPolicy = {[Field in keyof AuthoredCell]-?: Record<Operation, Field extends "content" ? "preparedContent" : Exclude<Source, "preparedContent">>};

export function createFormatOnlyTransferRecord(format: Immutable<CellFormat>): Immutable<AuthoredCell> {
  return ownData({content: {kind: "literal", input: "", value: null}, format});
}

/** Exhaustive authored-field contract. Calculated values, compiled programs and
 * spill ownership are separate stores and never enter this transfer record. */
export const CELL_TRANSFER_FIELD_POLICY = ownData({
  content: {move: "preparedContent", copy: "preparedContent", fillCopy: "preparedContent", fillSeries: "preparedContent"},
  format: {move: "source", copy: "source", fillCopy: "source", fillSeries: "source"},
  hyperlink: {move: "source", copy: "source", fillCopy: "source", fillSeries: "destination"},
  note: {move: "source", copy: "source", fillCopy: "source", fillSeries: "destination"},
  commentThread: {move: "source", copy: "source", fillCopy: "source", fillSeries: "destination"},
} as const satisfies FieldPolicy);

/** Content is supplied by the formula/series participant. Keeping it mandatory
 * prevents copying cached output or untranslated formulas by accident. The field
 * contract is also the implementation, so a new authored owner cannot be omitted. */
export function createCellTransferRecord(input: {
  readonly operation: Operation;
  readonly source: Immutable<AuthoredCell> | undefined;
  readonly destination: Immutable<AuthoredCell> | undefined;
  readonly content: Immutable<CellContent>;
  readonly sourceBase?: Immutable<CellFormat>;
  readonly destinationAxisBase?: Immutable<CellFormat>;
}): Immutable<AuthoredCell> {
  const result: Record<string, unknown> = {};
  for (const field of Object.keys(CELL_TRANSFER_FIELD_POLICY) as (keyof AuthoredCell)[]) {
    const policy = CELL_TRANSFER_FIELD_POLICY[field][input.operation];
    const value = field === "format"
      ? input.source?.format === undefined && equalData(input.sourceBase, input.destinationAxisBase) ? undefined
        : settleRecordFormat(input.sourceBase ?? input.source?.format, input.destinationAxisBase)
      : policy === "preparedContent" ? input.content : input[policy]?.[field];
    if (value !== undefined) result[field] = value;
  }
  return ownData(result as unknown as AuthoredCell);
}
