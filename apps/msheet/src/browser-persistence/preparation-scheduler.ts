import type {WorkbookPreparationScheduler} from "@msheet/workbook-runtime";

/** Give the browser a task boundary after approximately one frame's share of
 * preparation. Individual synchronous phases may still exceed this interval. */
export function createWorkbookPreparationScheduler(sliceMs = 8): WorkbookPreparationScheduler {
  let lastYield = performance.now();
  return () => {
    if (performance.now() - lastYield < sliceMs) return;
    return new Promise(resolve => setTimeout(() => {lastYield = performance.now(); resolve();}, 0));
  };
}
