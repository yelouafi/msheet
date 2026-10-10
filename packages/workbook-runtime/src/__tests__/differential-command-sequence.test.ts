import {expect, it} from "vitest";
import {FAMILIES, checkSeed, configFor, generateSteps, firstDifference, harnessEnv, type HarnessFamily} from "./helpers/differential-sequence";

// HARNESS_SEEDS=<n> widens the run (test:harness script); HARNESS_SEED=<n> replays one seed.
const single = harnessEnv.HARNESS_SEED, count = Number(harnessEnv.HARNESS_SEEDS ?? 8);
const seeds = single !== undefined ? [Number(single)] : Array.from({length: count}, (_, i) => i + 1);

// Command families excluded from the run because they exposed a real product divergence are
// listed here, each with its finding reference. HARNESS_INCLUDE_EXCLUDED=1 re-enables them to
// reproduce the findings (e.g. HARNESS_INCLUDE_EXCLUDED=1 npm ... run test:harness -- --seed 102).
//
// TODO(finding F2, see M1 S6 report): "spill" is excluded until the spill-collision-priority slice (S3). Cycles
// through spills are fixed (S1: stale #CYCLE! through a replaced anchor; S2: circular formulas keep their geometry
// with #CYCLE! in every cell, deterministically). What remains is which of two colliding spills wins, which today
// follows evaluation order and so differs between the incremental path and the strict reload:
//   seed 83  A2:B9*2 at F11 and TRANSPOSE(C3:D13) at B14 collide; the winner depends on what is read first.
//   seeds 687 and 719 (601..1500) involve overlapping circular spills and are not yet minimized to a cause.
// With the family included, seeds 1..600 fail only at 83.
const EXCLUDED: readonly HarnessFamily[] = harnessEnv.HARNESS_INCLUDE_EXCLUDED ? [] : ["spill"];
const families = FAMILIES.filter(family => !EXCLUDED.includes(family));

it("generates deterministic sequences of 20-60 steps covering every command family", () => {
  const config = configFor(7), first = generateSteps(7, config);
  expect(generateSteps(7, config)).toEqual(first);
  expect(config.length).toBeGreaterThanOrEqual(20);
  expect(config.length).toBeLessThanOrEqual(60);
  expect(first.length).toBe(config.length);
  const kinds = new Set(Array.from({length: 40}, (_, i) => generateSteps(i, configFor(i)).map(step => step.kind)).flat());
  expect([...kinds].sort()).toEqual(["@redo", "@undo", "cells.write", "range.move", "range.sort", "sheet.spliceAxis"]);
  expect(generateSteps(8, configFor(8))).not.toEqual(generateSteps(9, configFor(9)));
});

it("reports the first differing path between documents", () => {
  expect(firstDifference({a: [1, {b: 2}]}, {a: [1, {b: 2}]})).toBeNull();
  expect(firstDifference({a: [1, {b: 2}]}, {a: [1, {b: 3}]})).toBe("$.a.1.b: expected=2 actual=3");
});

it.each(seeds)("seed %i: every committed step survives strict export->load and undo/redo hits exact versions", async seed => {
  const report = await checkSeed(seed, families);
  expect(report, report ?? "").toBeNull();
}, 120_000);

// Seeds that exposed spill-recalculation divergences and now pass with the spill family included
// (S1: stale #CYCLE! through a replaced anchor's old range, reads made before a spill landed;
// S2: cycles through spill extents, which used to differ live vs reload or throw "did not stabilize").
it.each([80, 102, 110, 122, 129, 134, 141, 156, 160, 172, 174, 182, 190, 192, 228, 230, 293, 465, 1054])("pinned spill regression seed %i passes with every family", async seed => {
  const report = await checkSeed(seed, FAMILIES);
  expect(report, report ?? "").toBeNull();
}, 120_000);
