import {expect, it} from "vitest";
import {buildOpenFixture, OPEN_BENCHMARK_CASES, openFixtureWrites} from "../../benchmarks/open-fixture";

it("pins the four opt-in opening workloads", () => {
  expect(OPEN_BENCHMARK_CASES).toEqual([
    {name: "typical-100k", rows: 10_000, profile: "typical"},
    {name: "typical-1m", rows: 100_000, profile: "typical"},
    {name: "all-formula-500k", rows: 50_000, profile: "all-formula"},
    {name: "all-formula-1m", rows: 100_000, profile: "all-formula", paths: ["native", "reopen"]},
  ]);
});

it("builds the capacity benchmark's literal 6/2/2 typical profile through public commands", async () => {
  expect([...openFixtureWrites(1, "typical")]).toEqual([
    {row: 0, col: 0, input: "0"}, {row: 0, col: 1, input: "1"}, {row: 0, col: 2, input: "2"},
    {row: 0, col: 3, input: "3"}, {row: 0, col: 4, input: "4"}, {row: 0, col: 5, input: "5"},
    {row: 0, col: 6, input: "t0-6"}, {row: 0, col: 7, input: "t0-7"},
    {row: 0, col: 8, input: "=A1+B1"}, {row: 0, col: 9, input: "=SUM(A1:F1)"},
  ]);
  const runtime = await buildOpenFixture(2, "typical");
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheetOrder).toEqual(["sheet-1"]);
    expect(document.sheets["sheet-1"].cells).toHaveLength(20);
    expect(document.results.cells["sheet-1"]).toHaveLength(20);
    expect(document.results.formulaEvaluations["sheet-1"]).toHaveLength(4);
    expect(snapshot.cell("sheet-1", {row: 1, col: 7})?.value).toBe("t1-7");
    expect(snapshot.cell("sheet-1", {row: 1, col: 8})?.value).toEqual({kind: "number", value: 21});
    expect(snapshot.cell("sheet-1", {row: 1, col: 9})?.value).toEqual({kind: "number", value: 75});
  } finally {runtime.dispose();}
});

it("builds the all-formula profile with published chain results and no literal cells", async () => {
  const runtime = await buildOpenFixture(2, "all-formula");
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheets["sheet-1"].cells).toHaveLength(20);
    expect(document.results.cells["sheet-1"]).toHaveLength(20);
    expect(document.results.formulaEvaluations["sheet-1"]).toHaveLength(20);
    expect(snapshot.cell("sheet-1", {row: 0, col: 0})?.input).toBe("=1");
    expect(snapshot.cell("sheet-1", {row: 1, col: 9})?.input).toBe("=I2+1");
    expect(snapshot.cell("sheet-1", {row: 1, col: 9})?.value).toEqual({kind: "number", value: 11});
  } finally {runtime.dispose();}
});
