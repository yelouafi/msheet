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

/** Destination mutations accepted by the contiguous move transaction. */
export type WorkbookRangeMoveDestinationWrite = Extract<
  CellWrite,
  { kind: "transfer" | "delete" }
>;

export type WorkbookRangeMoveTargetPlacement =
  | { kind: "overwrite" }
  | { kind: "insertCells"; shift: "down" | "right" };

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function isWorkbookRangeMoveDestinationWriteUnchecked(
  write: unknown,
): write is WorkbookRangeMoveDestinationWrite {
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
export function isWorkbookRangeMoveDestinationWrite(
  write: unknown,
): write is WorkbookRangeMoveDestinationWrite {
  try {
    return isWorkbookRangeMoveDestinationWriteUnchecked(write);
  } catch {
    return false;
  }
}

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
