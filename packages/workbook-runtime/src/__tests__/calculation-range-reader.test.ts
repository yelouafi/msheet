import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {CellEditor} from "../internal/cell-store";
import type {CellFieldReader} from "../internal/cell-field";
import {logicalStorageData} from "./helpers/logical-storage-data";
import {strictReload} from "./helpers/strict-reload";
import {prepareCalculation} from "../features/calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {readStoredCell} from "../internal/cell-store";
import type {CalculatedCell} from "../model/workbook";
import type {GeneratedCell} from "../model/generated-sheet";

const sheetId = "sheet-1", options = {rows: 150, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};

function compare(fast: WorkbookRuntime, slow: WorkbookRuntime) {
  const left = fast.read().state, right = slow.read().state;
  expect(fast.snapshot().document()).toEqual(slow.snapshot().document());
  for (const key of ["cells", "dependencies", "readIndex", "formulaEvaluations", "spillAnchors", "volatileFormulas"] as const)
    expect(logicalStorageData(left.calculation[key]), key).toEqual(logicalStorageData(right.calculation[key]));
  expect(left.evaluation).toEqual(right.evaluation);
}

async function withSlowReader<Result>(run: () => Promise<Result>): Promise<Result> {
  const slow = vi.spyOn(CellEditor.prototype, "prepareFieldSelector").mockImplementation(function (this: CellEditor<unknown>,
    select: (read: CellFieldReader) => object | undefined) {
    return (row: number, col: number) => {
      const read = this.readFields(row, col);
      return read ? select(read) : null;
    };
  } as typeof CellEditor.prototype.prepareFieldSelector);
  try {return await run();} finally {slow.mockRestore();}
}

it("matches the alternate scalar reader through range edits, spill, cycle, copy, structure, history and reload", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2024-01-01T00:00:00Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.5);
  const fast = new WorkbookRuntime(options, () => {}), slow = new WorkbookRuntime(options, () => {});
  const execute = async (command: Parameters<WorkbookRuntime["execute"]>[0]) => {
    const first = await fast.execute(command), second = await withSlowReader(() => slow.execute(command));
    expect([first.status, second.status]).toEqual(["committed", "committed"]);
    compare(fast, slow);
    return [first, second] as const;
  };
  try {
    await execute({kind: "cells.write", sheetId, writes: [
      ...Array.from({length: 130}, (_, row) => ({row, col: 0, input: "1"})),
      {row: 0, col: 1, input: "=SUM(A1:A130)"}, {row: 0, col: 2, input: "=SUM(A1:A130)"},
    ]});
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "3"}]});
    await execute({kind: "cells.write", sheetId, writes: [
      {row: 63, col: 0, input: "={5;6}"}, {row: 64, col: 0, input: ""},
      {row: 96, col: 0, input: "=A1+1"}, {row: 127, col: 0, input: "text"},
    ]});
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 143});
    await execute({kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId,
      sourceRange: {start: {row: 0, col: 1}, end: {row: 0, col: 2}}, targetStart: {row: 1, col: 1}});
    const inserted = await execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 10, count: 1});
    for (const [index, runtime] of [fast, slow].entries()) {
      const result = inserted[index];
      if (result.status !== "committed") throw Error("Missing history");
      const restore = () => runtime.restore(result.commit.history, "undo");
      expect((index ? await withSlowReader(restore) : await restore()).status).toBe("committed");
    }
    compare(fast, slow);
    for (const [index, runtime] of [fast, slow].entries()) {
      const result = inserted[index];
      if (result.status !== "committed") throw Error("Missing history");
      const restore = () => runtime.restore(result.commit.history, "redo");
      expect((index ? await withSlowReader(restore) : await restore()).status).toBe("committed");
    }
    compare(fast, slow);
    await execute({kind: "cells.write", sheetId, writes: [{row: 97, col: 0, input: "=SUM(A1:A98)"}]});
    await execute({kind: "cells.write", sheetId, writes: [{row: 97, col: 0, input: "=A1+1"}]});
    strictReload(fast, options); strictReload(slow, options);
  } finally {fast.dispose(); slow.dispose(); vi.restoreAllMocks(); vi.useRealTimers();}
});

it("matches the alternate scalar reader for repeated, distinct and overlapping ranges beyond cache capacity", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2024-01-01T00:00:00Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.5);
  const wideOptions = {...options, rows: 5300};
  const fast = new WorkbookRuntime(wideOptions, () => {}), slow = new WorkbookRuntime(wideOptions, () => {});
  const execute = async (command: Parameters<WorkbookRuntime["execute"]>[0]) => {
    expect((await fast.execute(command)).status).toBe("committed");
    expect((await withSlowReader(() => slow.execute(command))).status).toBe("committed");
    compare(fast, slow);
  };
  try {
    await execute({kind: "cells.write", sheetId, writes: [
      ...Array.from({length: 5200}, (_, row) => ({row, col: 0, input: "1"})),
      {row: 0, col: 1, input: "=SUM(A1:A5000)+SUM(A1:A5000)"},
      {row: 0, col: 2, input: "=SUM(A2501:A5200)+SUM(A2501:A5200)"},
      {row: 0, col: 3, input: "=SUM(A1:A4096)+SUM(A4097:A4608)+SUM(A4097:A4608)"},
    ]});
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 10000});
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 5400});
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 5120});
    await execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "2"}, {row: 5100, col: 0, input: "2"},
    ]});
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 10002});
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 5402});
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 5121});
  } finally {fast.dispose(); slow.dispose(); vi.restoreAllMocks(); vi.useRealTimers();}
});

it("keeps shifted overlapping SUM windows exact through an edit, history and strict reload", async () => {
  const shifted = {...options, rows: 1020};
  const runtime = new WorkbookRuntime(shifted, () => {});
  try {
    const writes = [
      ...Array.from({length: 1009}, (_, row) => ({row, col: 0, input: "1"})),
      ...Array.from({length: 10}, (_, row) => ({row, col: 1, input: `=SUM(A${row + 1}:A${row + 1000})`})),
    ];
    expect((await runtime.execute({kind: "cells.write", sheetId, writes})).status).toBe("committed");
    const initial = runtime.snapshot().document();
    const changed = await runtime.execute({kind: "cells.write", sheetId,
      writes: [{row: 500, col: 0, input: "5"}]});
    if (changed.status !== "committed") throw Error("Expected edit history");
    const addresses = Array.from({length: 10}, (_, row) => ({sheetId, row, col: 1}));
    for (const {row} of addresses) {
      expect(runtime.snapshot().cell(sheetId, {row, col: 1})?.value).toEqual({kind: "number", value: 1004});
      const trace = readStoredCell(runtime.read().state.calculation.dependencies[sheetId], row, 1);
      expect(trace.present && trace.value.values).toEqual([{sheet: "SHEET1", top: row, bottom: row + 999, left: 0, right: 0}]);
    }
    const after = runtime.snapshot().document();
    expect(strictReload(runtime, shifted, addresses)).toMatchObject({report: {changedCells: 0},
      values: Array.from({length: 10}, () => ({kind: "number", value: 1004}))});
    expect((await runtime.restore(changed.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(initial);
    expect((await runtime.restore(changed.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("reads a spill alias through its anchor on every repeated range visit", async () => {
  const runtime = new WorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "={5;6}"}, {row: 2, col: 0, input: "3"},
      {row: 0, col: 1, input: "=SUM(A1:A3)+SUM(A1:A3)"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 28});
    const edit = await runtime.execute({kind: "cells.write", sheetId,
      writes: [{row: 0, col: 0, input: "={7;8}"}]});
    if (edit.status !== "committed") throw Error("Expected edit history");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 36});
    expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 28});
    expect((await runtime.restore(edit.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 36});
  } finally {runtime.dispose();}
});

it("charges overlapping cache hits and returns fresh numeric objects to custom functions", async () => {
  const probe: FormulaFunctionPack = {functions: [{id: "freshread", canonicalName: "FRESHREAD", category: "test",
    impl: (_args, ctx) => {
      const first = ctx.getRangeValues("Sheet1", 0, 0, 0, 0)[0][0];
      const second = ctx.getRangeValues("Sheet1", 0, 0, 0, 0)[0][0];
      return {kind: "number" as const, value: first !== second ? 1 : 0};
    }}]};
  const runtime = new WorkbookRuntime({...options, formulaFunctionPacks: [...FORMULA_FUNCTION_PACKS, probe]}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...Array.from({length: 5}, (_, row) => ({row, col: 0, input: "1"})),
      {row: 0, col: 1, input: "=FRESHREAD()"},
      {row: 1, col: 1, input: "=SUM(A1:A4)+SUM(A2:A5)"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 8});
  } finally {runtime.dispose();}

  const limited = new WorkbookRuntime({...options, calculationLimits: {maxCellReads: 7}}, () => {});
  try {
    expect((await limited.execute({kind: "cells.write", sheetId, writes: [
      ...Array.from({length: 5}, (_, row) => ({row, col: 0, input: "1"})),
      {row: 0, col: 1, input: "=SUM(A1:A4)+SUM(A2:A5)"},
    ]})).status).toBe("committed");
    expect(limited.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toMatchObject({kind: "error", type: "#CALC!"});
    expect(strictReload(limited, {...options, calculationLimits: {maxCellReads: 7}}).report)
      .toMatchObject({resourceErrors: 1, changedCells: 0});
  } finally {limited.dispose();}
});

it("charges cache hits after a prior calculated version until the read limit is exhausted", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2024-01-01T00:00:00Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.5);
  const limits = {maxCellReads: 8, maxMaterializedCells: 8};
  const fast = new WorkbookRuntime({...options, calculationLimits: limits}, () => {});
  const slow = new WorkbookRuntime({...options, calculationLimits: limits}, () => {});
  const setup = {kind: "cells.write" as const, sheetId, writes: [
    {row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
    {row: 3, col: 0, input: "4"}, {row: 0, col: 1, input: "=SUM(A1:A4)+SUM(A1:A4)"},
  ]};
  try {
    expect((await fast.execute(setup)).status).toBe("committed");
    expect((await withSlowReader(() => slow.execute(setup))).status).toBe("committed");
    compare(fast, slow);
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 20});
    const extraRead = {kind: "cells.write" as const, sheetId,
      writes: [{row: 0, col: 1, input: "=SUM(A1:A4)+SUM(A1:A4)+A1"}]};
    expect((await fast.execute(extraRead)).status).toBe("committed");
    expect((await withSlowReader(() => slow.execute(extraRead))).status).toBe("committed");
    compare(fast, slow);
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toMatchObject({kind: "error", type: "#CALC!"});
  } finally {fast.dispose(); slow.dispose(); vi.restoreAllMocks(); vi.useRealTimers();}
});

it("reads generated values and covered blanks before the prepared scalar base", async () => {
  const runtime = new WorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
      {row: 0, col: 1, input: "=SUM(A1:A3)"},
    ]})).status).toBe("committed");
    const generated = new CellEditor<GeneratedCell>(null);
    generated.set(1, 0, {pivotId: "p", value: {kind: "number", value: 7}});
    const generatedCells = generated.finish().cells;
    const state = runtime.read().state, limits = resolveCalculationLimits();
    const input = () => ({
      sheets: state.document.sheets, names: state.document.namedRanges,
      previousVolatileFormulas: state.calculation.volatileFormulas,
      previousSpillAnchors: state.calculation.spillAnchors, previousReadIndex: state.calculation.readIndex,
      previousCells: state.calculation.cells, previousPrograms: state.calculation.programs,
      previousDependencies: state.calculation.dependencies, changes: {}, settings: state.document.settings,
      generated: {[sheetId]: {cells: generatedCells, regions: [{sheetId, anchor: {row: 1, col: 0},
        range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}, height: 2, width: 1}]}},
      registry: createFormulaEnvironment(FORMULA_FUNCTION_PACKS), now: new Date(0), limits,
      budget: createCommandBudget(limits), full: true,
    });
    const fast = prepareCalculation(input()), slow = await withSlowReader(async () => prepareCalculation(input()));
    expect(logicalStorageData(fast.cells)).toEqual(logicalStorageData(slow.cells));
    expect(logicalStorageData(fast.dependencies)).toEqual(logicalStorageData(slow.dependencies));
    expect(logicalStorageData(fast.readIndex)).toEqual(logicalStorageData(slow.readIndex));
    const sum = readStoredCell<CalculatedCell>(fast.cells[sheetId], 0, 1);
    expect(sum.present && sum.value.value).toEqual({kind: "number", value: 8});
  } finally {runtime.dispose();}
});
