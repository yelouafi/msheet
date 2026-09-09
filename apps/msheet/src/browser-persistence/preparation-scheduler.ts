import type {WorkbookPreparationScheduler} from "@msheet/workbook-runtime";

/** Give the browser a task boundary after approximately one frame's share of
 * preparation. Individual synchronous phases may still exceed this interval. */
export function createWorkbookPreparationScheduler(): WorkbookPreparationScheduler {
  let lastYield = performance.now();
  return () => {
    if (performance.now() - lastYield < 8) return Promise.resolve();
    return new Promise(resolve => setTimeout(() => {lastYield = performance.now(); resolve();}, 0));
  };
}
