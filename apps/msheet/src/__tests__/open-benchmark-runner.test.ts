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
