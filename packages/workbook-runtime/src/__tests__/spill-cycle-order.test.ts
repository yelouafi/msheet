import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {clear, expectConsistent, resultsAfter, write} from "./helpers/spill-sequences";

const writes = [
  write("B3", "=TRANSPOSE(A3:C5)"),
  write("C10", "=SORT(A4:E12)"),
  write("B2", "=UNIQUE(D1:F11)"),
  write("C1", '=FILTER(D4:E7,C6:D13>3,"none")'),
];

function permutations<T>(items: readonly T[]): T[][] {
  if (items.length === 0) return [[]];
  return items.flatMap((item, index) => permutations(items.filter((_, other) => index !== other)).map(rest => [item, ...rest]));
}

it("seed 687: four plain writes leave B2 blocked, live and after recomputation", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (const command of writes) expect((await runtime.execute(command)).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "error", type: "#SPILL!"});
    expect(runtime.snapshot().document().results.cells["sheet-1"]).toHaveLength(56);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())),
      {formulaFunctionPacks: fullPreset, resultAgreement: "recompute"}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "error", type: "#SPILL!"});
      expect(loaded.runtime.snapshot().document().results.cells).toEqual(runtime.snapshot().document().results.cells);
    } finally { loaded.runtime.dispose(); }
  } finally { runtime.dispose(); }
});

it("a blocked self-reading spill becomes circular only while unblocked and strictly reloads after every edit", async () => {
  // Excel 16.113.3, 2026-10-12, probe-blocked-cycle.json case blocked-self:
  // blocked A1 is #SPILL! even after rebuild. Unblocked geometry follows owner decision Q2.
  const steps = [write("A2", "x"), write("A1", "=ROW(A1:A3)+COUNTA(A2:A3)"), clear("A2"), write("A2", "x")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps.slice(0, 1))).toEqual({A2: '"x"'});
  expect(await resultsAfter(steps.slice(0, 2))).toEqual({A1: "#SPILL!", A2: '"x"'});
  expect(await resultsAfter(steps.slice(0, 3))).toEqual({A1: "#CYCLE![3x1]", A2: "#CYCLE![c]", A3: "#CYCLE![c]"});
  expect(await resultsAfter(steps)).toEqual({A1: "#SPILL!", A2: '"x"'});
});

it("seed 687: all 24 write orders publish identical cells and spills and survive strict reload at every step", async () => {
  const orders = permutations(writes);
  expect(orders).toHaveLength(24);
  const results = [];
  for (const order of orders) {
    results.push(await resultsAfter(order));
    await expectConsistent(order);
  }
  expect(results).toHaveLength(24);
  for (const result of results) {
    expect(Object.keys(result)).toHaveLength(56);
    expect(Object.fromEntries(Object.entries(result).filter(([, value]) => !value.endsWith("[c]"))))
      .toEqual({C1: "#VALUE!", B2: "#SPILL!", B3: "#CYCLE![3x3]", C10: "#CYCLE![9x5]"});
    const children = Object.values(result).filter(value => value.endsWith("[c]"));
    expect(children).toHaveLength(52);
    for (const child of children) expect(child).toBe("#CYCLE![c]");
    expect(result).toEqual(results[0]);
  }
});
