import {WorkbookRuntime} from "../../../src/WorkbookRuntime";
import {loadWorkbookRuntime} from "../../../src/index";
import {readStoredCell} from "../../../src/internal/cell-store";
import {cellCodec} from "../../../src/internal/cell-store-root";
import {assertComparatorParity, benchmarkDiagnostic, benchmarkRepresentation} from "./codec";
import {calculatedCensus, assertRepresentation} from "./census";
import {installProbe} from "./probe";
import {FORMULA_FUNCTION_PACKS} from "../../../../formula-packs-full-preset/src/index";

type Scenario = "distinct" | "overlap" | "repeated";
const sheetId = "sheet-1";
const probe = benchmarkDiagnostic ? installProbe() : undefined;
let runtime: WorkbookRuntime;
let beforeEdits: ReturnType<WorkbookRuntime["snapshot"]>;
let count: number, width: number, dataRows: number, scenario: Scenario;
let dispersedHistory: any;

function census() {
  const cells = runtime.read().state.calculation.cells[sheetId];
  if (!!(cellCodec(cells) as any)?.benchmarkReference !== (benchmarkRepresentation === "reference"))
    throw Error("Calculated store root uses the wrong codec.");
  const value = calculatedCensus(cells);
  assertRepresentation(value, benchmarkRepresentation);
  return value;
}
function summary() {
  const state = runtime.read().state;
  const cells = state.calculation.cells[sheetId], dependencies = state.calculation.dependencies[sheetId];
  return Array.from({length: count}, (_, row) => {
    const cell = readStoredCell(cells, row, 1), trace = readStoredCell(dependencies, row, 1);
    return [cell.present ? cell.value : null, trace.present ? trace.value : null];
  }).concat(Array.from({length: 5}, (_, row) => {
    const cell = readStoredCell(cells, row, 2);
    return [cell.present ? cell.value : null, null];
  }));
}
async function execute(command: Parameters<WorkbookRuntime["execute"]>[0]) {
  const beforeCounters = probe?.snapshot();
  const started = performance.now(), result = await runtime.execute(command);
  const ms = performance.now() - started;
  if (result.status !== "committed") throw Error(`Command rejected: ${result.status}`);
  return {ms, history: result.commit.history, commandCounters: beforeCounters && probe?.since(beforeCounters)};
}
function extras() {return {census: census(), counters: probe?.snapshot()};}

const api = {
  mode: benchmarkRepresentation,
  diagnostic: benchmarkDiagnostic,
  async init(next: Scenario) {
    assertComparatorParity();
    scenario = next; count = 20; width = next === "repeated" ? 1024 : 256;
    dataRows = next === "distinct" ? count * width : next === "overlap" ? count + width - 1 : width;
    runtime = new WorkbookRuntime({rows: dataRows + 2, cols: 4,
      formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
    const writes = Array.from({length: dataRows}, (_, row) => ({row, col: 0, input: "1"}));
    const data = await execute({kind: "cells.write", sheetId, writes});
    return {scenario, dataRows, count, width, dataMs: data.ms,
      commandCounters: data.commandCounters, ...extras()};
  },
  async first() {
    const writes = Array.from({length: count}, (_, row) => {
      const start = scenario === "distinct" ? row * width + 1 : scenario === "overlap" ? row + 1 : 1;
      return {row, col: 1, input: `=SUM(A${start}:A${start + width - 1})`};
    });
    writes.push(...["=TRUE()", '="text"', "=1/0", "=FALSE()", "=0"].map((input, row) => ({row, col: 2, input})));
    const result = await execute({kind: "cells.write", sheetId, writes});
    beforeEdits = runtime.snapshot();
    return {ms: result.ms, commandCounters: result.commandCounters, summary: summary(), ...extras()};
  },
  async single() {
    const result = await execute({kind: "cells.write", sheetId,
      writes: [{row: Math.floor(width / 2), col: 0, input: "2"}]});
    return {ms: result.ms, commandCounters: result.commandCounters, summary: summary(), ...extras()};
  },
  async clustered() {
    const result = await execute({kind: "cells.write", sheetId,
      writes: Array.from({length: 20}, (_, row) => ({row, col: 0, input: "3"}))});
    return {ms: result.ms, commandCounters: result.commandCounters, summary: summary(), ...extras()};
  },
  async dispersed() {
    const writes = Array.from({length: 20}, (_, index) => ({row: scenario === "distinct"
      ? index * width + Math.floor(width / 2) : scenario === "overlap" ? index * 10 + 50 : index * 50,
      col: 0, input: "4"}));
    const result = await execute({kind: "cells.write", sheetId, writes});
    dispersedHistory = result.history;
    const after = runtime.read().state, edited = summary();
    if ((await runtime.restore(result.history, "undo")).status !== "committed") throw Error("Undo rejected");
    const undone = summary();
    if ((await runtime.restore(result.history, "redo")).status !== "committed") throw Error("Redo rejected");
    if (runtime.read().state !== after) throw Error("Redo did not restore exact version.");
    const redone = summary();
    return {ms: result.ms, commandCounters: result.commandCounters, edited, undone, redone, ...extras()};
  },
  async full() {
    const result = await execute({kind: "workbook.recalculate", mode: "all"});
    return {ms: result.ms, commandCounters: result.commandCounters, summary: summary(), ...extras()};
  },
  async finish() {
    const retained = beforeEdits.cell(sheetId, {row: 0, col: 1})?.value;
    if (JSON.stringify(retained) !== JSON.stringify({kind: "number", value: width}))
      throw Error("Retained snapshot changed.");
    const document = runtime.snapshot().document();
    const started = performance.now();
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
    const reloadMs = performance.now() - started;
    if (loaded.status !== "loaded") throw Error("Reload rejected");
    const reloaded = Array.from({length: count}, (_, row) => loaded.runtime.snapshot().cell(sheetId, {row, col: 1})?.value ?? null);
    loaded.runtime.dispose();
    const final = {summary: summary(), reloaded, reloadMs, historyPresent: !!dispersedHistory, ...extras()};
    runtime.dispose();
    return final;
  },
};
Object.assign(window, {calculatedRepresentationBenchmark: api});
