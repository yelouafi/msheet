import {expect} from "vitest";
import {loadWorkbookRuntime, type WorkbookLoadReport, type WorkbookRuntime} from "../../index";

type LoadOptions = Parameters<typeof loadWorkbookRuntime>[1];
/** Exports the runtime's current document and loads it back in the default strict agreement under the given
 * options. Returns the load report and the reloaded runtime's value at each requested address (for example a
 * #CALC! that recomputation agrees with), and always disposes the reloaded runtime. */
export function strictReload(runtime: Pick<WorkbookRuntime, "snapshot">, options: LoadOptions,
  addresses: readonly {sheetId: string; row: number; col: number}[] = []): {report: WorkbookLoadReport; values: unknown[]} {
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const outcome = loadWorkbookRuntime(document, options, error => {throw error;});
  expect(outcome.status, JSON.stringify(outcome)).toBe("loaded");
  if (outcome.status !== "loaded") throw new Error("unreachable");
  try {
    const values = addresses.map(a => outcome.runtime.snapshot().cell(a.sheetId, {row: a.row, col: a.col})?.value);
    expect(outcome.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
    return {report: outcome.report, values};
  } finally { outcome.runtime.dispose(); }
}
