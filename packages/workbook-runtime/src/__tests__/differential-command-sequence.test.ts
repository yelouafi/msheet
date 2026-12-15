import {expect, it} from "vitest";
import {FAMILIES, LOW_CALCULATION_LIMITS, LOW_LIMIT_EXPECTED_REJECTION_CODES, checkSeed, configFor, generateSteps, firstDifference, harnessEnv,
  type HarnessFamily, type HarnessStats} from "./helpers/differential-sequence";

// HARNESS_SEEDS=<n> widens the run (test:harness script); HARNESS_SEED=<n> replays one seed.
const single = harnessEnv.HARNESS_SEED, count = Number(harnessEnv.HARNESS_SEEDS ?? 8);
const seeds = single !== undefined ? [Number(single)] : Array.from({length: count}, (_, i) => i + 1);

// Every family runs, spills included: the winner of two colliding spills is decided by what the previous
// version showed (owner decision Q1), so the incremental path and the strict reload agree.
const families = FAMILIES;

it("generates deterministic sequences of 20-60 steps covering every command family", () => {
  const config = configFor(7), first = generateSteps(7, config);
  expect(generateSteps(7, config)).toEqual(first);
  expect(config.length).toBeGreaterThanOrEqual(20);
  expect(config.length).toBeLessThanOrEqual(60);
  expect(first.length).toBe(config.length);
  const kinds = new Set(Array.from({length: 40}, (_, i) => generateSteps(i, configFor(i)).map(step => step.kind)).flat());
  expect([...kinds].sort()).toEqual(["@redo", "@undo", "cells.write", "filter.reapply", "filter.remove", "filter.set", "range.autofill", "range.copy", "range.fill", "range.move", "range.pasteSpecial", "range.sort", "sheet.setAxisVisibility", "sheet.spliceAxis"]);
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
// S2: cycles through spill extents, which used to differ live vs reload or throw "did not stabilize";
// S3: which of two colliding spills shows, seeds 83, 269, 673, 719 and 1387).
const spillRegressionFamilies: readonly HarnessFamily[] = ["write", "formula", "spill", "structure", "move", "sort", "history"];
it.each([80, 83, 102, 110, 122, 129, 134, 141, 156, 160, 172, 174, 182, 190, 192, 228, 230, 269, 293, 465, 673, 719, 1054, 1387])("pinned spill regression seed %i passes with its original families", async seed => {
  const report = await checkSeed(seed, spillRegressionFamilies);
  expect(report, report ?? "").toBeNull();
}, 120_000);

// The low-limit variant: the same sequences under per-formula limits that the hot area's ranges and arrays exceed, so
// committed steps produce resource #CALC! (live, after undo/redo, and in every strict reload). A resource error is
// stored as an ordinary #CALC! value that recomputation must agree with, whatever the order the edits arrived in.
const lowLimitStats: HarnessStats = {committedWithResourceError: 0};
it.each(seeds)("low-limit seed %i: strict export->load and undo/redo agree while formulas show resource #CALC!", async seed => {
  const report = await checkSeed(seed, FAMILIES, {calculationLimits: LOW_CALCULATION_LIMITS, expectedRejections: LOW_LIMIT_EXPECTED_REJECTION_CODES, stats: lowLimitStats});
  expect(report, report ?? "").toBeNull();
}, 120_000);

it("the low-limit variant is not vacuous: committed steps produced resource errors", () => {
  expect(lowLimitStats.committedWithResourceError).toBeGreaterThan(0);
});

it.each([17, 29])("edge-growth seed %i survives native reload after every insertion and exact undo/redo", async seed => {
  const {mulberry32, runSequence} = await import("./helpers/differential-sequence");
  const random = mulberry32(seed);
  const steps: import("./helpers/differential-sequence").HarnessStep[] = [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 3, input: "7"}, {row: 0, col: 0, input: "=D4"}]},
  ];
  for (let n = 0; n < 6; n++) steps.push({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: n % 2 ? "column" : "row", operation: "insert", index: 2 + Math.floor(random() * 2), count: 1});
  steps.push({kind: "@undo"}, {kind: "@redo"});
  expect(steps).toHaveLength(9);
  const rejections: string[] = [];
  expect(await runSequence(steps, {rows: 4, cols: 4, sheets: 1, length: 9}, rejections)).toBeNull();
  expect(rejections).toEqual([]);
});

it.each(seeds)("indexed range seed %i preserves chart reads, strict reload and exact history", async seed => {
  const {runSequence, EXPECTED_REJECTION_CODES} = await import("./helpers/differential-sequence");
  const config = configFor(seed), rows = seed % 2 === 0, sheetId = "sheet-1";
  const matrix = [["Month", "Sales", "Costs", "Profit"], ["Jan", "10", "4", "6"], ["Feb", "20", "6", "14"], ["Mar", "30", "8", "22"]];
  const steps: import("./helpers/differential-sequence").HarnessStep[] = [
    {kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: rows ? c : r, col: rows ? r : c, input})))},
    {kind: "chart.create", definition: {sheetId, name: "Indexed", zIndex: 0,
      anchor: {cell: {row: 20, col: 8}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "column", source: {kind: "range", sheetId, orientation: rows ? "rows" : "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}}},
        series: [1, 3, 2].map((coordinate, i) => ({name: ["Revenue", "Profit", "Costs"][i], sourceLine: {sheetId,
          range: rows ? {start: {row: coordinate, col: 1}, end: {row: coordinate, col: 3}} : {start: {row: 1, col: coordinate}, end: {row: 3, col: coordinate}}}}))}}},
    ...generateSteps(seed, config),
  ];
  expect(steps).toHaveLength(config.length + 2);
  const rejections: string[] = [];
  expect(await runSequence(steps, config, rejections)).toBeNull();
  expect(rejections.filter(entry => !EXPECTED_REJECTION_CODES.includes(entry.slice(entry.indexOf(":") + 1)))).toEqual([]);
}, 120_000);

it.each([11, 42])("authored-axis seed %i strictly reloads format, clear-format and write commands after every step", async seed => {
  const {runSequence} = await import("./helpers/differential-sequence");
  const config = {...configFor(seed), authoredAxes: true, length: 40};
  const steps = generateSteps(seed, config, ["format", "clearFormat", "write"]);
  expect(steps).toHaveLength(40);
  expect([...new Set(steps.map(step => step.kind))].sort()).toEqual(["cells.clearFormatting", "cells.format", "cells.write"]);
  const rejections: string[] = [];
  const stats: HarnessStats = {committedWithResourceError: 0, committedWithExplicitDefault: 0};
  expect(await runSequence(steps, config, rejections, stats)).toBeNull();
  expect(rejections.length).toBeGreaterThan(0);
  expect([...new Set(rejections.map(entry => entry.split(":")[1]))]).toEqual(["unchanged"]);
  expect(stats.committedWithExplicitDefault).toBeGreaterThan(0);
}, 120_000);

it("whole-axis seed 73 generates row, column and sheet clears with strict reload after each step", async () => {
  const {runSequence} = await import("./helpers/differential-sequence");
  const config = {...configFor(73), authoredAxes: true, length: 60};
  const steps = [
    {kind: "cells.clearFormatting" as const, sheetId: "sheet-1", ranges: [{start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}]},
    ...generateSteps(73, config, ["wholeAxisClear", "format", "write"]),
  ];
  expect(steps).toHaveLength(61);
  const clears = steps.flatMap(step => step.kind === "cells.clearAll" || step.kind === "cells.clearFormatting" ? [{kind: step.kind, ranges: step.ranges}] : []);
  expect(clears).toHaveLength(21);
  expect([...new Set(clears.map(step => step.kind))].sort()).toEqual(["cells.clearAll", "cells.clearFormatting"]);
  expect([...new Set(clears.map(step => [step.ranges[0].end.row === 1048575, step.ranges[0].end.col === 16383].join(":")))].sort())
    .toEqual(["false:true", "true:false", "true:true"]);
  const rejections: string[] = [];
  expect(await runSequence(steps, config, rejections)).toBeNull();
  expect([...new Set(rejections.map(entry => entry.split(":")[1]))]).toEqual(["unchanged"]);
}, 120_000);

it.each([11, 42, 73])("whole-axis Format seed %i strictly reloads every commit with column and default row runs", async seed => {
  const {runSequence} = await import("./helpers/differential-sequence");
  const config = {...configFor(seed), authoredAxes: true, length: 60};
  const steps = generateSteps(seed, config, ["wholeAxisFormat", "format", "write", "history"]);
  expect(steps).toHaveLength(60);
  const formats = steps.flatMap(step => step.kind === "cells.formatRanges" ? [step] : []);
  expect(formats).toHaveLength(seed === 11 ? 15 : seed === 42 ? 12 : 14);
  expect([...new Set(formats.map(step => [step.ranges[0].end.row === 1048575, step.ranges[0].end.col === 16383].join(":")))].sort())
    .toEqual(["false:true", "true:false", "true:true"]);
  const rejections: string[] = [];
  expect(await runSequence(steps, config, rejections)).toBeNull();
  expect(rejections.filter(entry => !entry.endsWith(":unchanged"))).toEqual([]);
}, 120_000);


it.each([11, 42, 73])("whole-axis COPY seed %i strictly reloads sentinel captures and pastes after every step", async seed => {
  const {runSequence} = await import("./helpers/differential-sequence");
  const config = {...configFor(seed), authoredAxes: true, length: 40};
  const steps = generateSteps(seed, config, ["wholeAxisCopy", "write", "format", "history"]);
  expect(steps).toHaveLength(40);
  const copies = steps.flatMap(step => step.kind === "range.copy" && step.captureAxis ? [step] : []);
  expect(copies).toHaveLength(seed === 11 ? 6 : 9);
  expect([...new Set(copies.map(step => step.sourceRange.end.row === 1048575 ? step.sourceRange.end.col === 16383 ? "sheet" : "columns" : "rows"))].sort()).toEqual(seed === 11 ? ["columns", "sheet"] : ["columns", "rows", "sheet"]);
  const rejections: string[] = [];
  expect(await runSequence(steps, config, rejections)).toBeNull();
  expect(rejections.filter(entry => !entry.endsWith(":unchanged"))).toEqual([]);
}, 120_000);

it.each([11, 42, 73])("whole-axis CUT seed %i strictly reloads sentinel column, row and sheet moves after every step", async seed => {
  const {runSequence} = await import("./helpers/differential-sequence");
  const config = {...configFor(seed), sheets: 2, authoredAxes: true, length: 40};
  const steps = generateSteps(seed, config, ["wholeAxisMove", "write", "format", "history"]);
  expect(steps).toHaveLength(40);
  const moves = steps.flatMap(step => step.kind === "range.move" ? [step] : []);
  expect(moves).toHaveLength(seed === 11 ? 6 : 9);
  expect([...new Set(moves.map(step => step.sourceRange.end.row === 1048575 ? step.sourceRange.end.col === 16383 ? "sheet" : "columns" : "rows"))].sort())
    .toEqual(seed === 11 ? ["columns", "sheet"] : ["columns", "rows", "sheet"]);
  const rejections: string[] = [];
  expect(await runSequence(steps, config, rejections)).toBeNull();
  expect(rejections.filter(entry => !entry.endsWith(":unchanged"))).toEqual([]);
}, 120_000);


it.each([11, 42, 73])("worksheet CF/DV seed %i strictly reloads whole and edge rules after every step", async seed => {
  const {runSequence, EXPECTED_REJECTION_CODES} = await import("./helpers/differential-sequence");
  const config = {...configFor(seed), length: 60, calculationLimits: {maxCellReads: 200000}};
  const steps = generateSteps(seed, config, ["worksheetCF", "worksheetDV", "write", "structure", "wholeAxisMove", "wholeAxisCopy", "sort", "history"]);
  expect(steps).toHaveLength(60);
  const rules = steps.flatMap(step => step.kind === "conditionalFormat.create" || step.kind === "dataValidation.create" ? [step] : []);
  expect(rules).toHaveLength(seed === 42 ? 10 : 14);
  expect([...new Set(rules.map(step => step.kind))].sort()).toEqual(["conditionalFormat.create", "dataValidation.create"]);
  expect([...new Set(rules.map(step => step.definition.ranges[0].end.row === 1048575 ? "column" : "row"))].sort()).toEqual(["column", "row"]);
  expect([...new Set(rules.map(step => step.definition.ranges[0].start.row === 0 || step.definition.ranges[0].start.col === 0 ? "whole" : "edge"))].sort()).toEqual(["edge", "whole"]);
  const rejections: string[] = [];
  expect(await runSequence(steps, config, rejections)).toBeNull();
  expect(rejections.filter(entry => !EXPECTED_REJECTION_CODES.includes(entry.slice(entry.indexOf(":") + 1)))).toEqual([]);
}, 120_000);

it.each([11, 42, 73])("worksheet formula CF/DV seed %i strictly reloads whole and edge rules after structural edits", async seed => {
  const {runSequence, EXPECTED_REJECTION_CODES} = await import("./helpers/differential-sequence");
  const config = {...configFor(seed), length: 60, calculationLimits: {maxCellReads: 200000}};
  const steps = generateSteps(seed, config, ["worksheetFormulaCF", "worksheetFormulaDV", "write", "structure", "history"]);
  expect(steps).toHaveLength(60);
  const rules = steps.flatMap(step => step.kind === "conditionalFormat.create" || step.kind === "dataValidation.create" ? [step] : []);
  expect(rules).toHaveLength(seed === 73 ? 24 : 22);
  expect([...new Set(rules.map(step => step.kind))].sort()).toEqual(["conditionalFormat.create", "dataValidation.create"]);
  expect([...new Set(rules.map(step => step.definition.ranges[0].end.row === 1048575 ? "column" : "row"))].sort()).toEqual(["column", "row"]);
  expect([...new Set(rules.map(step => step.definition.ranges[0].start.row === 0 || step.definition.ranges[0].start.col === 0 ? "whole" : "edge"))].sort()).toEqual(["edge", "whole"]);
  const rejections: string[] = [];
  expect(await runSequence(steps, config, rejections)).toBeNull();
  expect(rejections.filter(entry => !EXPECTED_REJECTION_CODES.includes(entry.slice(entry.indexOf(":") + 1)))).toEqual([]);
}, 120_000);


it.each([11, 42, 73])("filtered-region seed %i exercises both shift axes/directions, insertCells and both duplicate commands", async seed => {
  const {generateFilteredSteps, runSequence} = await import("./helpers/differential-sequence");
  const scenarios = ["shift", "paste", "rangeDuplicates", "tableDuplicates"] as const;
  const generated = scenarios.map(scenario => generateFilteredSteps(seed, scenario));
  expect(generated.map(steps => steps.length)).toEqual([8, 5, 5, 6]);
  expect(generated[0].flatMap(step => step.kind === "range.shiftCells" ? [`${step.axis}:${step.operation}`] : []))
    .toEqual(["row:delete", "row:insert", "column:insert", "column:delete"]);
  expect(generated[1][2]).toMatchObject({kind: "range.copy", targetPlacement: {kind: "insertCells", shift: "down"}});
  expect(generated[2][2].kind).toBe("range.removeDuplicates");
  expect(generated[3][3].kind).toBe("table.removeDuplicates");
  for (const steps of generated) {
    const rejections: string[] = [];
    const failure = await runSequence(steps, {rows: 30, cols: 10, sheets: 1, length: steps.length}, rejections);
    expect(failure, JSON.stringify(failure)).toBeNull();
    expect(rejections).toEqual([]);
  }
});
