import type { CellCoord, SelectionRange } from "@msheet/core/types";
import type { WorkbookRangeFillMetadataPlan } from "./fill";
import {
  isWorkbookCellMaterialization,
  isWorkbookCellTransferPayload,
} from "./cell-transfer";
import type {
  CellWrite,
  CellWriteResult,
  WorkbookReferenceMoveError,
  WorkbookRuntimeIdentity,
} from "./workbook-kernel-shared";

/** Destination mutations accepted by atomic contiguous range transactions. */
export type WorkbookRangeBundleDestinationWrite = Extract<
  CellWrite,
  { kind: "transfer" | "delete" }
>;

/** @deprecated Prefer the format-neutral bundle destination name. */
export type WorkbookRangeMoveDestinationWrite = WorkbookRangeBundleDestinationWrite;

export type WorkbookRangeMoveTargetPlacement =
  | { kind: "overwrite" }
  | { kind: "insertCells"; shift: "down" | "right" };

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function isWorkbookRangeBundleDestinationWriteUnchecked(
  write: unknown,
): write is WorkbookRangeBundleDestinationWrite {
  if (!isRecord(write) || !("kind" in write)) {
    return false;
  }
  const candidate = write as Record<string, unknown>;
  if (
    typeof candidate.sheetId !== "string"
    || typeof candidate.row !== "number"
    || !Number.isSafeInteger(candidate.row)
    || candidate.row < 0
    || typeof candidate.col !== "number"
    || !Number.isSafeInteger(candidate.col)
    || candidate.col < 0
  ) return false;
  if (candidate.kind === "delete") return true;
  if (candidate.kind !== "transfer") return false;

  const payload = candidate.payload;
  if (!isWorkbookCellTransferPayload(payload)) return false;
  if (candidate.input !== undefined && typeof candidate.input !== "string") {
    return false;
  }
  if (
    candidate.formulaMode !== undefined
    && candidate.formulaMode !== "user"
    && candidate.formulaMode !== "canonical"
  ) return false;
  if (candidate.materialization !== undefined) {
    const materialization = candidate.materialization;
    if (
      !isWorkbookCellMaterialization(materialization)
      || candidate.formulaMode !== undefined
    ) return false;
  }
  return true;
}

/** Total runtime guard for JavaScript callers and broader host-side write plans. */
export function isWorkbookRangeBundleDestinationWrite(
  write: unknown,
): write is WorkbookRangeBundleDestinationWrite {
  try {
    return isWorkbookRangeBundleDestinationWriteUnchecked(write);
  } catch {
    return false;
  }
}

/** @deprecated Prefer the format-neutral bundle destination guard. */
export const isWorkbookRangeMoveDestinationWrite = isWorkbookRangeBundleDestinationWrite;

/**
 * Complete Workbook-owned input for one ordinary contiguous Cut -> Paste All.
 *
 * The host supplies only destination writes and destination metadata. Workbook
 * derives the source deletion/metadata clear from `sourceRange`, rewrites all
 * durable reference owners, and publishes the whole move atomically.
 */
export interface WorkbookRangeMoveBundleInput {
  sourceRuntimeIdentity: WorkbookRuntimeIdentity;
  sourceRuntimeRevision: number;
  sourceSheetId: string;
  targetSheetId: string;
  sourceRange: SelectionRange;
  targetStart: CellCoord;
  targetWrites: readonly WorkbookRangeMoveDestinationWrite[];
  targetMetadataPlan: WorkbookRangeFillMetadataPlan;
  /** Defaults to ordinary overwrite placement. */
  targetPlacement?: WorkbookRangeMoveTargetPlacement;
}

export type WorkbookRangeMoveBundleResult =
  | (Extract<CellWriteResult, { ok: true }> & { changed?: boolean })
  | Extract<CellWriteResult, { ok: false }>
  | { ok: false; error: WorkbookReferenceMoveError };

/** Formula/reference origin for one detached, relatively placed payload. */
export interface WorkbookRangePlacementReferenceOrigin {
  /** Effective formula host, using a live renamed sheet when provenance resolves. */
  sheetName: string;
  /** Captured formula host before a same-runtime source sheet was renamed. */
  authoredSheetName?: string;
  range: SelectionRange;
}

/**
 * Complete Workbook-owned input for one detached target placement.
 *
 * Target geometry is already absolute, while cell and rule formulas remain
 * authored at `referenceOrigin`. Workbook applies the structural edit to the
 * detached references first, then performs relative placement translation.
 * No source cell or source-owned range store is cleared by this transaction.
 */
export interface WorkbookRangePlacementBundleInput {
  referenceOrigin: WorkbookRangePlacementReferenceOrigin;
  targetSheetId: string;
  targetStart: CellCoord;
  targetWrites: readonly WorkbookRangeBundleDestinationWrite[];
  targetMetadataPlan: WorkbookRangeFillMetadataPlan;
  targetPlacement: Extract<
    WorkbookRangeMoveTargetPlacement,
    { kind: "insertCells" }
  >;
}

export type WorkbookRangePlacementBundleResult = WorkbookRangeMoveBundleResult;

/** Format-neutral input for one Delete Cells, Shift Up/Left command. */
export interface WorkbookRangeDeleteCellsInput {
  sheetId: string;
  range: SelectionRange;
  shift: "up" | "left";
}

export interface WorkbookRangeDeleteCellsError {
  code:
    | "invalidDeleteInput"
    | "missingTargetSheet"
    | "invalidTargetRange"
    | "deleteShiftConflict";
  message: string;
}

export type WorkbookRangeDeleteCellsResult =
  | { ok: true; changed: true }
  | { ok: false; error: WorkbookRangeDeleteCellsError };
