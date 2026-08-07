import { expect, test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
} from "./harness";

interface PivotWorkerPerformanceResult {
  coldMs: number;
  hotMs: number;
  sourceMembers: number;
  warmWorkerNewSourceMs: number;
}

const VLRP_ROW_COUNT = 9_988;
const VLRP_FIELD_COUNT = 13;
const COLD_BUDGET_MS = 200;
const WARM_NEW_SOURCE_BUDGET_MS = 120;
const HOT_BUDGET_MS = 50;

test("benchmarks VLRP-scale PivotTable worker performance", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1_000,
    height: 700,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    const serialized = await view.evaluate(`(async () => {
      const { pivotComputationWorkerExecutor } = await import(
        '/src/workers/pivot-computation-worker-executor.ts'
      );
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
        };
      };
      const cold = await measure(firstInput);
      const hot = await measure(firstInput);
      const warmWorkerNewSource = await measure(secondInput);
      return JSON.stringify({
        coldMs: cold.durationMs,
        hotMs: hot.durationMs,
        sourceMembers: cold.sourceMembers,
        warmWorkerNewSourceMs: warmWorkerNewSource.durationMs,
      });
    })()`);
    const result = JSON.parse(
      String(serialized),
    ) as PivotWorkerPerformanceResult;

    console.log("VLRP-scale PivotTable worker benchmark", result);
    expect(result.sourceMembers).toBe(12_495);
    expect(result.coldMs).toBeLessThan(COLD_BUDGET_MS);
    expect(result.warmWorkerNewSourceMs)
      .toBeLessThan(WARM_NEW_SOURCE_BUDGET_MS);
    expect(result.hotMs).toBeLessThan(HOT_BUDGET_MS);
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "pivot-performance-failure",
    );
    throw new Error(
      `Bun WebView PivotTable performance benchmark failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);
