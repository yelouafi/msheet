import type { CellData } from "@msheet/core/types";
import type { DocumentSnapshot, CellRangeSnapshot } from "./document-snapshot";
import type { FormulaRecalcPlan } from "./recalc";
import type { PivotRuntimeSnapshot } from "./pivot/orchestrator";
import type { WorkbookRuntimeIdentity } from "./workbook-kernel-shared";

declare const WORKBOOK_HISTORY_CHECKPOINT: unique symbol;

/**
 * An engine-issued, process-local undo/redo handle.
 *
 * Its payload is deliberately kept outside the public object in a private
 * WeakMap. Consumers can retain and return the handle, but cannot inspect,
 * mutate, serialize, or manufacture a usable checkpoint.
 */
export interface WorkbookHistoryCheckpoint {
  readonly [WORKBOOK_HISTORY_CHECKPOINT]: true;
}

export interface DocumentHistoryCheckpointPayload {
  kind: "document";
  document: DocumentSnapshot;
  formulaRecalcPlan: FormulaRecalcPlan;
  pivotRuntime: PivotRuntimeSnapshot;
  counters: {
    sheet: number;
    table: number;
    nextBorderWriteOrder: number;
    conditionalFormat: number;
    dataValidation: number;
    sheetObject: number;
  };
}

export interface CellHistoryCheckpointPayload {
  kind: "cell";
  sheetId: string;
  row: number;
  col: number;
  cell: CellData | undefined;
}

export interface CellRangeHistoryCheckpointPayload {
  kind: "cellRange";
  snapshot: CellRangeSnapshot;
}

export type WorkbookHistoryCheckpointPayload =
  | DocumentHistoryCheckpointPayload
  | CellHistoryCheckpointPayload
  | CellRangeHistoryCheckpointPayload;

interface StoredWorkbookHistoryCheckpoint {
  owner: WorkbookRuntimeIdentity;
  payload: WorkbookHistoryCheckpointPayload;
}

const checkpointPayloads = new WeakMap<object, StoredWorkbookHistoryCheckpoint>();

export function createWorkbookHistoryCheckpoint(
  owner: WorkbookRuntimeIdentity,
  payload: WorkbookHistoryCheckpointPayload,
): WorkbookHistoryCheckpoint {
  const checkpoint = Object.freeze({}) as WorkbookHistoryCheckpoint;
  checkpointPayloads.set(checkpoint, { owner, payload });
  return checkpoint;
}

export function getWorkbookHistoryCheckpointPayload(
  owner: WorkbookRuntimeIdentity,
  checkpoint: WorkbookHistoryCheckpoint,
): WorkbookHistoryCheckpointPayload | undefined {
  if (
    typeof checkpoint !== "object"
    || checkpoint === null
  ) return undefined;
  const stored = checkpointPayloads.get(checkpoint);
  return stored?.owner === owner ? stored.payload : undefined;
}
