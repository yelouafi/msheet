import {loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../../runtime";

export async function createInteropDateGroupedPivot(bytes: Uint8Array) {
  const imported = await parseRuntimeXlsxWorkbook(bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  async function commit(command: WorkbookCommand) {
    const result = await runtime.execute(command);
    if (result.status !== "committed") throw Error(JSON.stringify(result));
  }
  try {
    await commit({kind: "cells.write", sheetId: "sheet-1", writes:
      ["2025-01-15", "2025-04-15", "2026-01-15", "2026-04-15"].map((input, row) => ({row: row + 1, col: 1, input}))});
    const pivot = runtime.snapshot().document().pivotTables["xlsx-pivot-table-2-1"];
    await commit({kind: "pivot.refresh", pivotIds: [pivot.id]});
    await commit({kind: "pivot.setDefinitions", updates: [{pivotId: pivot.id, definition: {
      ...pivot.definition, rowFieldIds: ["xlsx-pivot-source-1:field:2"], columnFieldIds: [],
      dateGroupings: [{fieldId: "xlsx-pivot-source-1:field:2", levels: ["year", "quarter"]}],
    }}]});
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document);
    if (runtime.snapshot() !== before || JSON.stringify(runtime.snapshot().document()) !== JSON.stringify(document)) throw Error("Export mutated its source");
    return exported;
  } finally {runtime.dispose();}
}
