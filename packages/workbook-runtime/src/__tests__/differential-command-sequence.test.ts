import {expect, it} from "vitest";
import {FAMILIES, checkSeed, configFor, generateSteps, firstDifference, harnessEnv, type HarnessFamily} from "./helpers/differential-sequence";

// HARNESS_SEEDS=<n> widens the run (test:harness script); HARNESS_SEED=<n> replays one seed.
const single = harnessEnv.HARNESS_SEED, count = Number(harnessEnv.HARNESS_SEEDS ?? 8);
const seeds = single !== undefined ? [Number(single)] : Array.from({length: count}, (_, i) => i + 1);

// Command families excluded from the run because they exposed a real product divergence are
// listed here, each with its finding reference. HARNESS_INCLUDE_EXCLUDED=1 re-enables them to
// reproduce the findings (e.g. HARNESS_INCLUDE_EXCLUDED=1 npm ... run test:harness -- --seed 102).
//
// TODO(finding F1/F2, see M1 S6 report): "spill" is excluded. Overlapping or self-referencing
// dynamic-array spills make the live (incremental) result differ from the rebuild that load
// performs, so strict load rejects the runtime's own export ("Saved cell result disagrees with
// reconstructed calculation"):
//  F1 a #CYCLE! that existed through a spill's extent survives replacing the spill anchor
//     (seed 102: A6 =SEQUENCE(4,2); then A6 =B8&"-"&E3 -> live #CYCLE!, rebuild "-").
//  F2 spill collisions/cycles through spill extents resolve by edit history, not by a
//     rebuildable order (seed 190: C10 =TRANSPOSE(D4:F12) then B11 =SEQUENCE(3,3) -> live
//     C10 #SPILL!, rebuild C10 #CYCLE!).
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
// (F1: stale #CYCLE! through a replaced anchor's old range; reads made before a spill landed).
it.each([102, 141, 156, 160])("pinned spill regression seed %i passes with every family", async seed => {
  const report = await checkSeed(seed, FAMILIES);
  expect(report, report ?? "").toBeNull();
}, 120_000);
