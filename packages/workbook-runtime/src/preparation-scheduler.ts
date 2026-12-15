/** Trusted host policy for yielding execution. Receives no workbook data or
 * publication authority; browser timers and task scheduling stay host-owned. */
export type WorkbookPreparationScheduler = () => void | Promise<void>;

/** Optional file-open checkpoints. Scheduling and cancellation belong to the host. */
export interface WorkbookOpenCheckpoints {
  readonly yieldControl?: () => Promise<void>;
  readonly onProgress?: (phase: string) => void;
}
