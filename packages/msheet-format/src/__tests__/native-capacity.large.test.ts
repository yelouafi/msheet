import {describe, expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, isCommittedWorkbookDocument, loadWorkbookRuntime, type WorkbookSnapshot} from "@msheet/workbook-runtime";
import {encodeRuntimeMsheetFile} from "../export-runtime-msheet";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

// Kept separate from the ordinary suite, like workbook-runtime's capacity cases.
// Also run directly with NODE_OPTIONS unset to prove the M1 default-heap target.
const BATCH = 20_000, options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
// The format package is browser-typed; only this separate Node capacity suite
// needs these measurement/independent gzip APIs, without adding Node app types.
const nodeProcess = (globalThis as unknown as {process: {
  version: string;
  env: Record<string, string | undefined>;
  memoryUsage(): {heapUsed: number};
  resourceUsage(): {maxRSS: number};
  getBuiltinModule(name: string): unknown;
}}).process;
const {getHeapStatistics} = nodeProcess.getBuiltinModule("node:v8") as {getHeapStatistics(): {heap_size_limit: number}};
const {gunzipSync} = nodeProcess.getBuiltinModule("node:zlib") as {gunzipSync(bytes: Uint8Array): Uint8Array};
type Write = {row: number; col: number; input: string};
type Probe = {row: number; col: number; value: number; formula?: string};

function* typicalCells(): Generator<Write> {
  for (let row = 0; row < 100_000; row++) {
    for (let col = 0; col < 6; col++) yield {row, col, input: String(row * 10 + col)};
    for (let col = 6; col < 8; col++) yield {row, col, input: `t${row}-${col}`};
    yield {row, col: 8, input: `=A${row + 1}+B${row + 1}`};
    yield {row, col: 9, input: `=SUM(A${row + 1}:F${row + 1})`};
  }
}

function* formulaCells(): Generator<Write> {
  for (let row = 0; row < 50_000; row++) {
    yield {row, col: 0, input: `=${row + 1}`};
    for (let col = 1; col < 10; col++) yield {row, col, input: `=${String.fromCharCode(64 + col)}${row + 1}+1`};
  }
}

// Same coordinates and inputs as the existing runtime large plain-cell case.
function* plainCells(): Generator<Write> {
  for (let index = 0; index < 333_333; index++) yield {row: Math.floor(index / 400), col: index % 400, input: String(index)};
}

function expectProbes(snapshot: WorkbookSnapshot, probes: readonly Probe[]) {
  for (const {row, col, value, formula} of probes) {
    const cell = snapshot.cell("sheet-1", {row, col});
    expect(cell?.value).toEqual({kind: "number", value});
    if (formula !== undefined) expect(cell?.input).toBe(formula);
  }
}

async function runCapacityCase(profile: string, rows: number, cols: number, writes: Iterable<Write>, cells: number, formulas: number, probes: readonly Probe[], strictExport = false) {
  let peakHeap = 0;
  const sample = () => {peakHeap = Math.max(peakHeap, nodeProcess.memoryUsage().heapUsed);};
  const phase = async <T>(name: string, work: () => T | Promise<T>): Promise<T> => {
    sample();
    const start = performance.now();
    const result = await work();
    sample();
    console.log(`[native-capacity ${profile}] ${name}: ${((performance.now() - start) / 1000).toFixed(3)} s`);
    return result;
  };
  console.log(`[native-capacity ${profile}] Node ${nodeProcess.version}, heap limit ${getHeapStatistics().heap_size_limit} bytes, NODE_OPTIONS=${nodeProcess.env.NODE_OPTIONS ?? "<unset>"}`);
  // Batch/phase samples plus timer samples during asynchronous compression.
  // Synchronous preparation can peak between samples; this is a sampled peak,
  // not a retained-memory measurement or a claimed continuous high-water mark.
  const sampling = setInterval(sample, 50);
  try {
    const adapter = new RuntimeMsheetFormatAdapter({...options, resultAgreement: "strict"});
    // This scope releases the disposed source runtime before strict import.
    const {source, bytes} = await (async () => {
      const runtime = createWorkbookRuntime({rows, cols, ...options}, error => {throw error;});
      try {
        await phase("build", async () => {
          let batch: Write[] = [];
          const flush = async () => {
            expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: batch})).status).toBe("committed");
            batch = [];
            sample();
          };
          for (const write of writes) {batch.push(write); if (batch.length === BATCH) await flush();}
          if (batch.length) await flush();
        });
        expectProbes(runtime.snapshot(), probes);
        const source = await phase("snapshot document", () => runtime.snapshot().document());
        expect(isCommittedWorkbookDocument(source)).toBe(true);
        expect(source.sheetOrder).toEqual(["sheet-1"]);
        expect(source.sheets["sheet-1"].cells).toHaveLength(cells);
        expect(source.results.cells["sheet-1"]).toHaveLength(cells);
        expect(source.results.formulaEvaluations["sheet-1"]).toHaveLength(formulas);
        const bytes = await phase(strictExport ? "strict adapter export" : "encode committed document", async () => {
          if (!strictExport) return encodeRuntimeMsheetFile(source);
          const exported = await adapter.export(source);
          expect(exported.diagnostics).toEqual([]);
          return exported.bytes;
        });
        return {source, bytes};
      } finally {await phase("release source runtime", () => runtime.dispose());}
    })();
    const jsonBytes = await phase("measure decompressed JSON", () => gunzipSync(bytes).byteLength);
    console.log(`[native-capacity ${profile}] compressed ${bytes.byteLength} bytes (${(bytes.byteLength / cells).toFixed(3)} B/cell), decompressed JSON ${jsonBytes} bytes (${(jsonBytes / cells).toFixed(3)} B/cell)`);
    expect(bytes.byteLength).toBeGreaterThan(0);
    expect(bytes.byteLength).toBeLessThanOrEqual(67_108_864);
    expect(jsonBytes).toBeGreaterThan(0);
    expect(jsonBytes).toBeLessThanOrEqual(268_435_456);

    const imported = await phase("strict adapter import", () => adapter.import(bytes));
    expect(imported.diagnostics).toEqual([]);
    const loaded = await phase("load workbook runtime", () => loadWorkbookRuntime(imported.document, {...options, resultAgreement: "strict"}, error => {throw error;}));
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(`Reload rejected: ${loaded.message}`);
    try {
      expectProbes(loaded.runtime.snapshot(), probes);
      await phase("compare reopened document", () => {
        const reopened = loaded.runtime.snapshot().document();
        expect(reopened.sheets["sheet-1"].cells).toHaveLength(cells);
        expect(reopened.results.cells["sheet-1"]).toHaveLength(cells);
        expect(reopened.results.formulaEvaluations["sheet-1"]).toHaveLength(formulas);
        expect(reopened).toEqual(source);
      });
    } finally {loaded.runtime.dispose();}
  } finally {
    clearInterval(sampling);
    sample();
    console.log(`[native-capacity ${profile}] batch/phase/timer-sampled peak heap ${peakHeap} bytes (${(peakHeap / cells).toFixed(1)} B/cell), process peak RSS ${nodeProcess.resourceUsage().maxRSS * 1024} bytes`);
  }
}

describe("native capacity through committed save and strict reopen", () => {
  it("saves and reopens 1M typical-mix cells within native byte caps", async () => {
    await runCapacityCase("typical 1M", 100_000, 10, typicalCells(), 1_000_000, 200_000, [
      {row: 0, col: 0, value: 0},
      {row: 99_999, col: 9, value: 5_999_955, formula: "=SUM(A100000:F100000)"},
      {row: 50_000, col: 8, value: 1_000_001, formula: "=A50001+B50001"},
    ]);
  }, 600_000);

  it("saves and reopens 500k all-formula cells within native byte caps", async () => {
    await runCapacityCase("all-formula 500k", 50_000, 10, formulaCells(), 500_000, 500_000, [
      {row: 0, col: 0, value: 1, formula: "=1"},
      {row: 49_999, col: 9, value: 50_009, formula: "=I50000+1"},
      {row: 25_000, col: 5, value: 25_006, formula: "=E25001+1"},
    ]);
  }, 600_000);

  it("saves and reopens the runtime's 333,333 plain-cell case within native byte caps", async () => {
    await runCapacityCase("plain 333333", 834, 400, plainCells(), 333_333, 0, [
      {row: 0, col: 0, value: 0}, {row: 833, col: 132, value: 333_332}, {row: 500, col: 7, value: 200_007},
    ], true);
  }, 600_000);
});
