import type {RectBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "./internal/owned-data";
import type {CellCoord} from "@msheet/core/types";

export interface RangeMoveRuleOwner {
  readonly kind: "conditionalFormat" | "dataValidation";
  readonly id: string;
  readonly sheetId: string;
}

export interface RangeMoveReferenceOwner {
  readonly kind: "partialReference";
  readonly id: string;
  readonly sheetId: string;
}

export interface CommandRejection {
  readonly status: "rejected";
  readonly code: string;
  readonly message: string;
  readonly owner?: RangeMoveRuleOwner | RangeMoveReferenceOwner;
  readonly pivotTableId?: string;
  readonly sourceId?: string;
  readonly blocking?: {
    readonly sheetId: string;
    readonly kind: "source" | "merge" | "table" | "pivot" | "cell" | "spill";
    readonly id?: string;
    readonly bounds: Immutable<RectBounds>;
  };
  /** The generated spill that prevents clearing an independently selected child. */
  readonly spill?: {
    readonly sheetId: string;
    readonly coord: Readonly<CellCoord>;
    readonly anchor: Readonly<CellCoord>;
    readonly range: Readonly<{start: Readonly<CellCoord>; end: Readonly<CellCoord>}>;
  };
}

/** Preserve every declared diagnostic while excluding private preparation data. */
export function ownCommandRejection(rejection: CommandRejection): Immutable<CommandRejection> {
  const details: {[Key in Exclude<keyof CommandRejection, "status" | "code" | "message">]-?: CommandRejection[Key]} = {
    owner: rejection.owner, spill: rejection.spill, pivotTableId: rejection.pivotTableId, sourceId: rejection.sourceId, blocking: rejection.blocking,
  };
  return ownData({status: rejection.status, code: rejection.code, message: rejection.message,
    ...Object.fromEntries(Object.entries(details).filter(([, value]) => value !== undefined))});
}
