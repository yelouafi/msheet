import {expect, it} from "vitest";
import {runOpenBenchmarkCases, type OpenBenchmarkResult} from "../../tests/perf-tools/open-benchmark-runner";

it("records construction and browser errors and continues every remaining case and path", async () => {
  const results: OpenBenchmarkResult[] = [];
  await runOpenBenchmarkCases([
    {name: "build-error", rows: 1, profile: "typical"},
    {name: "browser-error", rows: 2, profile: "typical"},
    {name: "healthy", rows: 3, profile: "all-formula"},
  ], {
    async construct(testCase) {if (testCase.name === "build-error") throw Error("fixture refused"); return testCase;},
    async exportFixture() {}, beforeMeasurements() {},
    async measure(testCase, path) {
      if (testCase.name === "browser-error" && path === "native") throw Error("browser refused");
      return {totalMs: 12};
    },
    async record(result) {results.push(result);},
  });
  expect(results).toEqual([
    {name: "build-error", cells: 10, profile: "typical", path: "native", status: "error", error: "Error: fixture refused"},
    {name: "build-error", cells: 10, profile: "typical", path: "xlsx", status: "error", error: "Error: fixture refused"},
    {name: "build-error", cells: 10, profile: "typical", path: "reopen", status: "error", error: "Error: fixture refused"},
    {name: "browser-error", cells: 20, profile: "typical", path: "native", status: "error", error: "Error: browser refused"},
    {name: "browser-error", cells: 20, profile: "typical", path: "xlsx", status: "ok", totalMs: 12},
    {name: "browser-error", cells: 20, profile: "typical", path: "reopen", status: "ok", totalMs: 12},
    {name: "healthy", cells: 30, profile: "all-formula", path: "native", status: "ok", totalMs: 12},
    {name: "healthy", cells: 30, profile: "all-formula", path: "xlsx", status: "ok", totalMs: 12},
    {name: "healthy", cells: 30, profile: "all-formula", path: "reopen", status: "ok", totalMs: 12},
  ]);
});

it.each(["native", "xlsx"] as const)("isolates a %s serialization failure to its dependent paths", async failedPath => {
  const results: OpenBenchmarkResult[] = [];
  await runOpenBenchmarkCases([{name: "fixture", rows: 1, profile: "typical"}], {
    async construct() {return {};},
    async exportFixture(_fixture, path) {if (path === failedPath) throw Error("export refused");},
    beforeMeasurements() {}, async measure() {return {totalMs: 12};},
    async record(result) {results.push(result);},
  });
  expect(results).toEqual(failedPath === "native" ? [
    {name: "fixture", cells: 10, profile: "typical", path: "native", status: "error", error: "Error: export refused"},
    {name: "fixture", cells: 10, profile: "typical", path: "xlsx", status: "ok", totalMs: 12},
    {name: "fixture", cells: 10, profile: "typical", path: "reopen", status: "error", error: "Error: export refused"},
  ] : [
    {name: "fixture", cells: 10, profile: "typical", path: "native", status: "ok", totalMs: 12},
    {name: "fixture", cells: 10, profile: "typical", path: "xlsx", status: "error", error: "Error: export refused"},
    {name: "fixture", cells: 10, profile: "typical", path: "reopen", status: "ok", totalMs: 12},
  ]);
});


it("constructs and exports only the selected native and restore paths", async () => {
  const results: OpenBenchmarkResult[] = [], exports: string[] = [];
  await runOpenBenchmarkCases([
    {name: "million", rows: 100_000, profile: "all-formula", paths: ["native", "reopen"] as const},
    {name: "failed", rows: 100_000, profile: "all-formula", paths: ["reopen"] as const},
  ], {
    async construct(testCase) {if (testCase.name === "failed") throw Error("fixture refused"); return testCase;},
    async exportFixture(_fixture, path) {exports.push(path);},
    beforeMeasurements() {}, async measure() {return {totalMs: 12};},
    async record(result) {results.push(result);},
  });
  expect(exports).toEqual(["native"]);
  expect(results).toEqual([
    {name: "million", cells: 1_000_000, profile: "all-formula", path: "native", status: "ok", totalMs: 12},
    {name: "million", cells: 1_000_000, profile: "all-formula", path: "reopen", status: "ok", totalMs: 12},
    {name: "failed", cells: 1_000_000, profile: "all-formula", path: "reopen", status: "error", error: "Error: fixture refused"},
  ]);
});

it("exports the native fixture for a restore-only case and isolates its serialization error", async () => {
  const results: OpenBenchmarkResult[] = [], exports: string[] = [], measured: string[] = [];
  await runOpenBenchmarkCases([
    {name: "restore", rows: 2, profile: "all-formula", paths: ["reopen"] as const},
    {name: "refused", rows: 3, profile: "all-formula", paths: ["reopen"] as const},
  ], {
    async construct(testCase) {return testCase.name;},
    async exportFixture(fixture, path) {exports.push(`${fixture}:${path}`); if (fixture === "refused") throw Error("native export refused");},
    beforeMeasurements() {},
    async measure(testCase, path) {measured.push(`${testCase.name}:${path}`); return {totalMs: 12};},
    async record(result) {results.push(result);},
  });
  expect(exports).toEqual(["restore:native", "refused:native"]);
  expect(measured).toEqual(["restore:reopen"]);
  expect(results).toEqual([
    {name: "restore", cells: 20, profile: "all-formula", path: "reopen", status: "ok", totalMs: 12},
    {name: "refused", cells: 30, profile: "all-formula", path: "reopen", status: "error", error: "Error: native export refused"},
  ]);
});
