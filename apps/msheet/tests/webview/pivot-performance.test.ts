import { afterAll, beforeAll, expect, test } from "bun:test";
import { resolve } from "node:path";
import { mkdir } from "node:fs/promises";
import { build } from "vite";

const appRoot = resolve(import.meta.dir, "../..");
const output = resolve(appRoot, ".tmp/pivot-performance-build");
let server: ReturnType<typeof Bun.serve>, origin: string;
beforeAll(async () => {
  // Compile the real executor and its worker without mounting an application.
  await build({root: appRoot, configFile: resolve(appRoot, "vite.config.ts"), logLevel: "warn",
    build: {outDir: output, emptyOutDir: true, lib: {
      entry: resolve(appRoot, "src/workers/pivot-computation-worker-executor.ts"), formats: ["es"], fileName: () => "executor.js",
    }},
  });
  const files = new Set<string>();
  for await (const file of new Bun.Glob("**/*").scan({cwd: output, onlyFiles: true})) files.add("/" + file);
  const inventories = [...files].filter(file => file === "/runtime-module-inventory.json" || file.startsWith("/runtime-worker-inventories/"));
  expect(inventories.some(file => /pivot-computation\.worker-.*\.json$/.test(file))).toBe(true);
  for (const file of inventories) {
    const inventory = await Bun.file(resolve(output, file.slice(1))).json();
    const modules = inventory.chunks.flatMap((chunk: {modules: {id: string; renderedLength: number}[]}) => chunk.modules)
      .filter((module: {renderedLength: number}) => module.renderedLength > 0);
    expect(modules.some((module: {id: string}) => /packages\/workbook\/|src\/store\//.test(module.id))).toBe(false);
  }
  server = Bun.serve({hostname: "127.0.0.1", port: 0, fetch(request) {
    const path = new URL(request.url).pathname;
    if (path === "/") return new Response('<!doctype html><title>Pivot worker benchmark</title>', {headers: {"Content-Type": "text/html"}});
    return files.has(path) ? new Response(Bun.file(resolve(output, path.slice(1)))) : new Response("Not found", {status: 404});
  }});
  origin = `http://127.0.0.1:${server.port}`;
}, 60_000);
afterAll(() => server?.stop(true));

interface PivotWorkerPerformanceResult {
  coldMs: number;
  hotMs: number;
  sourceMembers: number;
  warmWorkerNewSourceMs: number;
  workerCount: number;
  terminated: number;
  responsesOk: boolean;
  requests: boolean[];
  responses: boolean[];
  checks: {records: number; total: number; counts: {row: string; column: string; value: number}[]}[];
}

const VLRP_ROW_COUNT = 9_988;
const VLRP_FIELD_COUNT = 13;
const COLD_BUDGET_MS = 200;
const WARM_NEW_SOURCE_BUDGET_MS = 120;
const HOT_BUDGET_MS = 50;

test("benchmarks VLRP-scale PivotTable worker performance", async () => {
  await mkdir(resolve(appRoot, ".tmp"), {recursive: true});
  await using view = new Bun.WebView({
    width: 1_000,
    height: 700,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    const serialized = await view.evaluate(`(async () => {
      const NativeWorker = window.Worker, requests = [], responses = [];
      let workerCount = 0, terminated = 0, responsesOk = true;
      window.Worker = class extends NativeWorker {
        constructor(...args) {super(...args); workerCount++;
          this.addEventListener('message', event => {responsesOk &&= event.data.response?.ok === true;
            responses.push(event.data.response?.datasetOutputOmitted === true);});}
        terminate() {terminated++; super.terminate();}
        postMessage(message) {requests.push(message.request.datasetIncluded); super.postMessage(message);}
      };
      let pivotComputationWorkerExecutor;
      try {
        ({pivotComputationWorkerExecutor} = await import('/executor.js'));
      const fields = Array.from(
        { length: ${VLRP_FIELD_COUNT} },
        (_, index) => ({
          id: 'field-' + index,
          kind: 'text',
          name: 'Field ' + index,
        }),
      );
      const createRecords = (version) => Array.from(
        { length: ${VLRP_ROW_COUNT} },
        (_, row) => Object.fromEntries(fields.map((field, col) => [
          field.id,
          col === 0 ? 'Act ' + version + '-' + row
            : col === 1 ? ['MA', 'FR', 'EU'][row % 3]
              : col === 2
                ? ['Order', 'Decree', 'Law', 'Circular'][row % 4]
                : 'V' + version + 'C' + col + '-' + (row % 250),
        ])),
      );
      const definition = {
        rowFieldIds: ['field-1'],
        columnFieldIds: ['field-2'],
        filters: [],
        measures: [{
          id: 'count-acts',
          sourceFieldId: 'field-0',
          caption: 'Count of acts',
          summarizeBy: 'count',
        }],
      };
      const firstInput = {
        fields,
        records: createRecords(1),
        definition,
        locale: 'en-US',
      };
      const secondInput = {
        fields,
        records: createRecords(2),
        definition,
        locale: 'en-US',
      };
      const measure = async (input) => {
        const startedAt = performance.now();
        const output = await pivotComputationWorkerExecutor.execute(input).result;
        return {
          durationMs: performance.now() - startedAt,
          sourceMembers: output.sourceMembers.length,
          check: {records: output.result.sourceRecordCount,
            total: output.result.cells.find(cell => cell.role === 'grandTotal' && !cell.coordinates.row.length && !cell.coordinates.column.length)?.value?.value,
            counts: output.result.cells.filter(cell => cell.role === 'value').map(cell => ({
              row: cell.coordinates.row[0].value, column: cell.coordinates.column[0].value, value: cell.value.value,
            }))},
        };
      };
      const cold = await measure(firstInput);
      const hot = await measure(firstInput);
      const warmWorkerNewSource = await measure(secondInput);
      pivotComputationWorkerExecutor.dispose();
      return JSON.stringify({
        workerCount, terminated, responsesOk, requests, responses,
        checks: [cold.check, hot.check, warmWorkerNewSource.check],
        coldMs: cold.durationMs,
        hotMs: hot.durationMs,
        sourceMembers: cold.sourceMembers,
        warmWorkerNewSourceMs: warmWorkerNewSource.durationMs,
      });
      } finally {pivotComputationWorkerExecutor?.dispose(); window.Worker = NativeWorker;}
    })()`);
    const result = JSON.parse(
      String(serialized),
    ) as PivotWorkerPerformanceResult;

    console.log("VLRP-scale PivotTable worker benchmark", result);
    expect(result.workerCount).toBe(1);
    expect(result.terminated).toBe(1);
    expect(result.responsesOk).toBe(true);
    expect(result.checks).toHaveLength(3);
    expect(result.requests).toEqual([true, false, true]);
    expect(result.responses).toEqual([false, true, false]);
    const expected = new Map<string, number>();
    for (let row = 0; row < VLRP_ROW_COUNT; row++) {
      const key = `${["MA", "FR", "EU"][row % 3]}:${["Order", "Decree", "Law", "Circular"][row % 4]}`;
      expected.set(key, (expected.get(key) ?? 0) + 1);
    }
    for (const check of result.checks) {
      expect(check.records).toBe(VLRP_ROW_COUNT);
      expect(check.total).toBe(VLRP_ROW_COUNT);
      expect(check.counts).toHaveLength(12);
      expect(new Map(check.counts.map(cell => [`${cell.row}:${cell.column}`, cell.value]))).toEqual(expected);
    }
    expect(result.sourceMembers).toBe(12_495);
    expect(result.coldMs).toBeLessThan(COLD_BUDGET_MS);
    expect(result.warmWorkerNewSourceMs)
      .toBeLessThan(WARM_NEW_SOURCE_BUDGET_MS);
    expect(result.hotMs).toBeLessThan(HOT_BUDGET_MS);
  } catch (error) {
    const screenshotPath = resolve(appRoot, ".tmp/pivot-performance-failure.png");
    await Bun.write(screenshotPath, await view.screenshot({format: "png"}));
    throw new Error(
      `Bun WebView PivotTable performance benchmark failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);
