import assert from "node:assert/strict";
import {createWorkbookRuntime, type WorkbookCommandOutcome} from "@msheet/workbook-runtime";
import {encodeNativeDocumentV3} from "../src/native-document-v3";
import {RUNTIME_NATIVE_WORKBOOK_VERSION, RuntimeMsheetFormatAdapter} from "../src/runtime-msheet-adapter";

// Run with Bun from the repository root. Timings are observations, not CI limits.
const rows = Number(process.argv[2] ?? 10_000);
assert(Number.isSafeInteger(rows) && rows > 0 && rows <= 100_000);
const runtime = createWorkbookRuntime({rows: rows + 10, cols: 10}, () => {});
function committed(outcome: WorkbookCommandOutcome) {
  assert.equal(outcome.status, "committed", outcome.status === "rejected" ? JSON.stringify(outcome) : outcome.status);
}
committed(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
  {row: 0, col: 0, input: "Amount"},
  ...Array.from({length: rows}, (_, i) => ({row: i + 1, col: 0, input: String(i + 1)})),
]}));
committed(await runtime.execute({kind: "pivot.create", name: "Summary", sheetId: "sheet-1", anchor: {row: 0, col: 4},
  source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: rows, col: 0}},
    fieldIds: ["amount"], refreshPolicy: "manual"},
  definition: {rowFieldIds: [], columnFieldIds: [], filters: [],
    measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}}));
const snapshot = runtime.snapshot(), range = snapshot.pivotReports()[0]?.range;
assert(range);
let foundSum = false;
for (let row = range.start.row; row <= range.end.row; row++) {
  for (let col = range.start.col; col <= range.end.col; col++) {
    const value = snapshot.cell("sheet-1", {row, col})?.value;
    if (value && typeof value === "object" && value.kind === "number" && value.value === rows * (rows + 1) / 2) foundSum = true;
  }
}
assert(foundSum, "The Pivot must contain the independently computed sum.");
const captureStart = performance.now(), document = snapshot.document();
const captureMs = performance.now() - captureStart;
const adapter = new RuntimeMsheetFormatAdapter({});
const samples = [];
const compactDocument = encodeNativeDocumentV3(document);
for (let sample = 0; sample < 4; sample++) {
  const jsonStart = performance.now();
  const baseline = new TextEncoder().encode(JSON.stringify({format: "msheet", version: RUNTIME_NATIVE_WORKBOOK_VERSION, document: compactDocument}));
  const jsonMs = performance.now() - jsonStart;
  const start = performance.now(), pending = adapter.export(document);
  const synchronousExportMs = performance.now() - start;
  const exported = await pending, exportMs = performance.now() - start;
  assert.deepEqual(JSON.parse(new TextDecoder().decode(exported.bytes)), JSON.parse(new TextDecoder().decode(baseline)));
  const imported = await adapter.import(exported.bytes);
  assert.deepEqual(imported.document, document);
  if (sample > 0) samples.push({jsonMs, synchronousExportMs, exportMs, bytes: exported.bytes.length});
}
runtime.dispose();
console.log(JSON.stringify({rows, captureMs, warmups: 1, samples}, null, 2));
