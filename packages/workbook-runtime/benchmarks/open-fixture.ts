import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../src/index";

export type OpenProfile = "typical" | "all-formula";
export const OPEN_BENCHMARK_CASES = [
  {name: "typical-100k", rows: 10_000, profile: "typical"},
  {name: "typical-1m", rows: 100_000, profile: "typical"},
  {name: "all-formula-500k", rows: 50_000, profile: "all-formula"},
  {name: "all-formula-1m", rows: 100_000, profile: "all-formula", paths: ["native", "reopen"]},
] as const;
export function* openFixtureWrites(rows: number, profile: OpenProfile) {
  for (let row = 0; row < rows; row++) {
    if (profile === "typical") {
      for (let col = 0; col < 6; col++) yield {row, col, input: String(row * 10 + col)};
      for (let col = 6; col < 8; col++) yield {row, col, input: `t${row}-${col}`};
      yield {row, col: 8, input: `=A${row + 1}+B${row + 1}`};
      yield {row, col: 9, input: `=SUM(A${row + 1}:F${row + 1})`};
    } else {
      yield {row, col: 0, input: `=${row + 1}`};
      for (let col = 1; col < 10; col++) yield {row, col, input: `=${String.fromCharCode(64 + col)}${row + 1}+1`};
    }
  }
}

// Public command path, same 20k batches and 6/2/2 profile as native capacity.
export async function buildOpenFixture(rows: number, profile: OpenProfile) {
  const runtime = createWorkbookRuntime({rows, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    let writes: {row: number; col: number; input: string}[] = [];
    const flush = async () => {
      const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes});
      if (result.status !== "committed") throw Error(`Fixture build: ${JSON.stringify(result)}`);
      writes = [];
    };
    for (const write of openFixtureWrites(rows, profile)) {writes.push(write); if (writes.length === 20_000) await flush();}
    if (writes.length) await flush();
    return runtime;
  } catch (error) {runtime.dispose(); throw error;}
}
