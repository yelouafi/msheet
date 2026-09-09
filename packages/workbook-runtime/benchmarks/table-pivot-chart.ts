import assert from "node:assert/strict";
import {execFileSync} from "node:child_process";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookHistoryChange, type WorkbookSnapshot} from "../src/index";

declare const Bun: {version: string};
const count = Number(process.argv[2]), groups = Number(process.argv[3] ?? 20), sheetId = "sheet-1";
if (!process.argv[2]) {
  console.log(JSON.stringify({platform: process.platform, arch: process.arch, bun: Bun.version,
    note: "Fresh process per sample, default limits, synchronous executor, assertions outside command timings. Four columns per record, 20 row groups and four column groups."}));
  for (const records of [1_000, 10_000, 25_000]) for (let sample = 1; sample <= 3; sample++) {
    const output = execFileSync(process.execPath, [process.argv[1]!, String(records)], {encoding: "utf8", timeout: 300_000});
    console.log(JSON.stringify({...JSON.parse(output), sample}));
  }
  process.exit(0);
}
assert(Number.isSafeInteger(count) && count >= 80 && count <= 50_000);
assert(Number.isSafeInteger(groups) && groups > 0 && groups * 4 <= count);
const runtime = createWorkbookRuntime({rows: count + 10, cols: 12}, error => {throw error;});
const times: Record<string, number> = {};
async function execute(name: string, command: WorkbookCommand): Promise<WorkbookHistoryChange> {
  const start = performance.now(), result = await runtime.execute(command); times[name] = performance.now() - start;
  assert.equal(result.status, "committed", `${name}: ${JSON.stringify(result.status === "rejected" ? result : {status: result.status})}`);
  if (result.status !== "committed") throw Error(name);
  return result.commit.history;
}
const headers = ["Group", "Product", "Amount", "Double"];
const writes = headers.map((input, col) => ({row: 0, col, input}));
for (let index = 0; index < count; index++) {
  for (const [col, input] of [[0, `G${index % groups}`], [1, `P${Math.floor(index / groups) % 4}`], [2, String(index + 1)]] as const)
    writes.push({row: index + 1, col, input});
}
await execute("writeMs", {kind: "cells.write", sheetId, writes});
await execute("tableMs", {kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: count, col: 3}});
const columns = runtime.snapshot().tables["table-1"].columns;
await execute("columnFormulaMs", {kind: "table.setColumnFormula", tableId: "table-1", columnId: columns[3]!.id, formula: "=[@Amount]*2", overridePolicy: "replace"});
await execute("reportSheetMs", {kind: "sheet.create", name: "Report"});
await execute("pivotMs", {kind: "pivot.create", name: "Summary", sheetId: "sheet-2", anchor: {row: 0, col: 0},
  source: {kind: "table", tableId: "table-1", refreshPolicy: "manual"}, definition: {
    rowFieldIds: [columns[0]!.id], columnFieldIds: [columns[1]!.id], filters: [],
    measures: [{id: "sum", sourceFieldId: columns[3]!.id, caption: "Double", summarizeBy: "sum"}],
  }});
const anchor = {cell: {row: 0, col: 6}, offsetX: 0, offsetY: 0, width: 320, height: 240};
await execute("tableChartMs", {kind: "chart.create", definition: {sheetId, name: "Rows", anchor, zIndex: 0,
  chart: {source: {kind: "table", tableId: "table-1", orientation: "columns", columnIds: [columns[0]!.id, columns[2]!.id, columns[3]!.id]}}}});
await execute("pivotChartMs", {kind: "chart.create", definition: {sheetId: "sheet-2", name: "Summary", anchor, zIndex: 0,
  chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}}}});
function verify(snapshot: WorkbookSnapshot, offset: number, edited = false, sorted = false, refreshed = edited) {
  const table = snapshot.tables["table-1"]!;
  assert.deepEqual(table.range, {start: {row: offset, col: 0}, end: {row: count + offset, col: 3}});
  let readStart = performance.now();
  const chart = snapshot.chartData("object-1")!;
  times.tableChartReadMs ??= performance.now() - readStart;
  assert.equal(chart.categories.length, count); assert.equal(chart.series.length, 2);
  let previous = Infinity, sum = 0;
  for (let index = 0; index < count; index++) {
    const row = index + offset + 1;
    const amount = snapshot.cell(sheetId, {row, col: 2})?.value;
    assert(amount && typeof amount === "object" && amount.kind === "number");
    const value = amount.value; sum += value;
    assert.deepEqual(snapshot.cell(sheetId, {row, col: 3})?.value, {kind: "number", value: value * 2});
    assert.equal(snapshot.cell(sheetId, {row, col: 3})?.input, "=[@Amount]*2");
    assert.equal(chart.categories[index]!.text, snapshot.cell(sheetId, {row, col: 0})?.value);
    assert.equal(chart.series[0]!.points[index]!.y.numericValue, value);
    assert.equal(chart.series[1]!.points[index]!.y.numericValue, value * 2);
    if (sorted) assert(value <= previous); previous = value;
  }
  assert.equal(sum, count * (count + 1) / 2 + (edited ? 1000 : 0));
  const expected = new Map<string, number>();
  for (let index = 0; index < count; index++) {
    const key = `G${index % groups}|P${Math.floor(index / groups) % 4}`;
    expected.set(key, (expected.get(key) ?? 0) + (index + 1 + (refreshed && index === 0 ? 1000 : 0)) * 2);
  }
  readStart = performance.now();
  const pivot = snapshot.chartData("object-2")!;
  times.pivotChartReadMs ??= performance.now() - readStart;
  assert.equal(pivot.kind, "pivot"); assert.equal(pivot.categories.length, groups); assert.equal(pivot.series.length, 4);
  for (const series of pivot.series) for (const point of series.points)
    assert.equal(point.y.numericValue, expected.get(`${pivot.categories[point.index]!.text}|${series.name}`));
}
verify(runtime.snapshot(), 0);
const initial = runtime.snapshot(), changes: {history: WorkbookHistoryChange; before: WorkbookSnapshot; after: WorkbookSnapshot}[] = [];
async function change(name: string, command: WorkbookCommand) {
  const before = runtime.snapshot(), history = await execute(name, command);
  changes.push({history, before, after: runtime.snapshot()});
}
await change("editMs", {kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "1001"}]});
verify(runtime.snapshot(), 0, true, false, false); verify(initial, 0);
await change("refreshMs", {kind: "pivot.refresh", pivotIds: ["pivot-1"]}); verify(runtime.snapshot(), 0, true);
await change("sortMs", {kind: "table.sort", tableId: "table-1", keys: [{kind: "value", col: 2, order: "desc"}]}); verify(runtime.snapshot(), 0, true, true);
await change("insertRowMs", {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1}); verify(runtime.snapshot(), 1, true, true);
let start = performance.now(); const json = JSON.stringify(runtime.snapshot().document()); times.jsonExportMs = performance.now() - start;
start = performance.now(); const loaded = loadWorkbookRuntime(JSON.parse(json), {}, error => {throw error;}); times.reloadMs = performance.now() - start;
assert.equal(loaded.status, "loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
verify(loaded.runtime.snapshot(), 1, true, true); assert.deepEqual(loaded.runtime.snapshot().document(), runtime.snapshot().document());
for (const direction of ["undo", "redo"] as const) {
  let elapsed = 0;
  for (const item of direction === "undo" ? [...changes].reverse() : changes) {
    start = performance.now(); const result = await runtime.restore(item.history, direction); elapsed += performance.now() - start;
    assert.equal(result.status, "committed");
    assert.deepEqual(runtime.snapshot().document(), (direction === "undo" ? item.before : item.after).document());
  }
  times[`${direction}4Ms`] = elapsed;
}
verify(runtime.snapshot(), 1, true, true); verify(initial, 0);
console.log(JSON.stringify({records: count, occupiedCells: (count + 1) * 4, calculatedCells: count, pivotGroups: groups * 4,
  ...times, jsonBytes: Buffer.byteLength(json), retainedRssBytes: process.memoryUsage().rss}));
runtime.dispose(); loaded.runtime.dispose();
