/** Trusted host policy for yielding execution. Receives no workbook data or
 * publication authority; browser timers and task scheduling stay host-owned. */
export type WorkbookPreparationScheduler = () => void | Promise<void>;
