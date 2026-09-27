import {expect, it} from "vitest";
import {CalculationReads} from "../features/calculation-reads";

function populated() {
  const reads = new CalculationReads();
  reads.visibility("sheet1", 1, "hidden");
  reads.table("sales", "sheet-1");
  reads.function("sum", false);
  for (const kind of ["values", "inputs", "occupancy"] as const)
    reads.range(kind, {sheet: "sheet1", top: 0, bottom: 1, left: 0, right: 1});
  reads.name(" limit ", "sheet1", "sheet-1");
  return reads;
}

it("reuses an owned dependency snapshot only when all observed reads match", () => {
  const previous = populated().finish();
  expect(populated().finish(previous)).toBe(previous);
  const changes: ((reads: CalculationReads) => void)[] = [
    reads => reads.visibility("sheet1", 1, "filtered"),
    reads => reads.table("other", "sheet-1"),
    reads => reads.function("sum", true),
    ...(["values", "inputs", "occupancy"] as const).map(kind => (reads: CalculationReads) =>
      reads.range(kind, {sheet: "sheet1", top: 3, bottom: 4, left: 0, right: 1})),
    reads => reads.name("other", "sheet1", "sheet-1"),
  ];
  for (const change of changes) {
    const reads = populated(); change(reads);
    const next = reads.finish(previous);
    expect(next).not.toBe(previous);
    expect(next).not.toEqual(previous);
    expect(Object.isFrozen(next)).toBe(true);
    for (const entries of Object.values(next)) expect(Object.isFrozen(entries)).toBe(true);
  }
  expect(new CalculationReads().finish(previous)).not.toBe(previous);
  expect(previous).toEqual(populated().finish());
});

it("captures supplied mutable snapshots and detaches later collector changes", () => {
  const supplied = JSON.parse(JSON.stringify(populated().finish()));
  const reads = populated(), captured = reads.finish(supplied);
  supplied.values[0].top = 999;
  expect(captured.values[0].top).toBe(0);
  expect(Object.isFrozen(captured.values[0])).toBe(true);
  reads.range("values", {sheet: "sheet2", top: 0, bottom: 0, left: 0, right: 0});
  expect(captured.values).toHaveLength(1);
  expect(reads.finish(captured).values).toHaveLength(2);
  expect(Reflect.set(captured.values[0], "top", 999)).toBe(false);
});
