import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {planFormulaOrder, type FormulaLocation} from "../features/formula-order";
import {LocationCodec} from "../internal/location-codec";
import {readStoredCell} from "../internal/cell-store";
import {logicalStorageData} from "./helpers/logical-storage-data";
import * as programStorage from "../internal/stored-formula-program";

const sheetId = "sheet-1";
type Command = Parameters<WorkbookRuntime["execute"]>[0];

function compare(fast: WorkbookRuntime, fallback: WorkbookRuntime) {
  const left = fast.read().state, right = fallback.read().state;
  expect(fast.snapshot().document()).toEqual(fallback.snapshot().document());
  for (const key of ["cells", "dependencies", "readIndex", "formulaEvaluations", "spillAnchors", "volatileFormulas"] as const)
    expect(logicalStorageData(left.calculation[key]), key).toEqual(logicalStorageData(right.calculation[key]));
  expect(left.evaluation).toEqual(right.evaluation);
}

async function withoutDirectCursor<Result>(run: () => Promise<Result>): Promise<Result> {
  const spy = vi.spyOn(programStorage, "readStoredDirectReferencesAt").mockReturnValue(undefined);
  try {return await run();} finally {spy.mockRestore();}
}

async function withoutCombinedPaths<Result>(run: () => Promise<Result>): Promise<Result> {
  const direct = vi.spyOn(programStorage, "readStoredDirectReferencesAt").mockReturnValue(undefined);
  const scalar = vi.spyOn(programStorage, "evaluateStoredScalarProgram").mockReturnValue(undefined);
  try {return await run();} finally {scalar.mockRestore(); direct.mockRestore();}
}

it("matches interpreter and expanded order after edits through a compiled range", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2024-01-01T00:00:00Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.5);
  const options = {rows: 12, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const fast = new WorkbookRuntime(options, () => {}), fallback = new WorkbookRuntime(options, () => {});
  const execute = async (command: Command) => {
    const first = await fast.execute(command), second = await withoutCombinedPaths(() => fallback.execute(command));
    expect([first.status, second.status]).toEqual(["committed", "committed"]);
    compare(fast, fallback);
    return [first, second] as const;
  };
  try {
    await execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 1, col: 1, input: "abc"}, {row: 1, col: 2, input: "xy"},
      {row: 1, col: 3, input: "-7"}, {row: 1, col: 4, input: "=IF(A1,LEN(B2:C2),ABS(D2))"},
      {row: 1, col: 6, input: "=E2+1"},
    ]});
    const originalDirect = programStorage.readStoredDirectReferencesAt;
    const originalScalar = programStorage.evaluateStoredScalarProgram;
    let rangeCursorLength: number | undefined, compiledRangeResult: unknown;
    const direct = vi.spyOn(programStorage, "readStoredDirectReferencesAt").mockImplementation((...args) => {
      const result = originalDirect(...args);
      if (args[1] === 1 && args[2] === 4) rangeCursorLength = result?.length;
      return result;
    });
    const scalar = vi.spyOn(programStorage, "evaluateStoredScalarProgram").mockImplementation((...args) => {
      const result = originalScalar(...args);
      if (args[1].currentCell?.row === 1 && args[1].currentCell.col === 4) compiledRangeResult = result;
      return result;
    });
    try {
      expect((await fast.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "2"}]})).status).toBe("committed");
      expect(rangeCursorLength).toBeGreaterThan(0);
      expect(compiledRangeResult).toBeDefined();
    } finally {scalar.mockRestore(); direct.mockRestore();}
    expect((await withoutCombinedPaths(() => fallback.execute({kind: "cells.write", sheetId,
      writes: [{row: 0, col: 0, input: "2"}]}))).status).toBe("committed");
    compare(fast, fallback);
    expect(fast.snapshot().cell(sheetId, {row: 1, col: 4})?.value).toEqual({kind: "number", value: 3});
    const [first, second] = await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    expect(fast.snapshot().cell(sheetId, {row: 1, col: 4})?.value).toEqual({kind: "number", value: 7});
    for (const [runtime, result, old] of [[fast, first, false], [fallback, second, true]] as const) {
      if (result.status !== "committed") throw Error("Missing edit history");
      const undo = () => runtime.restore(result.commit.history, "undo");
      expect((old ? await withoutCombinedPaths(undo) : await undo()).status).toBe("committed");
    }
    compare(fast, fallback);
    for (const [runtime, result, old] of [[fast, first, false], [fallback, second, true]] as const) {
      if (result.status !== "committed") throw Error("Missing edit history");
      const redo = () => runtime.restore(result.commit.history, "redo");
      expect((old ? await withoutCombinedPaths(redo) : await redo()).status).toBe("committed");
    }
    compare(fast, fallback);
    const reloaded: WorkbookRuntime[] = [];
    try {
      for (const runtime of [fast, fallback]) {
        const loaded = WorkbookRuntime.fromDocument(JSON.parse(JSON.stringify(runtime.snapshot().document())),
          {...options, resultAgreement: "strict"}, () => {});
        expect(loaded.status).toBe("loaded");
        if (loaded.status === "loaded") reloaded.push(loaded.runtime);
      }
      expect(reloaded).toHaveLength(2);
      compare(reloaded[0], reloaded[1]);
    } finally {for (const runtime of reloaded) runtime.dispose();}
  } finally {fast.dispose(); fallback.dispose(); vi.restoreAllMocks(); vi.useRealTimers();}
});

it("uses the packed direct cursor on incremental edits, independently of scalar compilation, and falls back for names", async () => {
  const runtime = new WorkbookRuntime({rows: 12, cols: 6, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute({kind: "name.setFormula", name: "Rate", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=2"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "4"},
      {row: 0, col: 1, input: "=A1+1"}, {row: 0, col: 2, input: "=B1+Rate"},
      {row: 0, col: 3, input: "=SUM(A1:A2)+B1"},
    ]})).status).toBe("committed");
    const read = programStorage.readStoredDirectReferencesAt;
    const visited: {col: number; direct: boolean}[] = [];
    const spy = vi.spyOn(programStorage, "readStoredDirectReferencesAt").mockImplementation((cells, row, col) => {
      const cursor = read(cells, row, col);
      visited.push({col, direct: cursor !== undefined});
      return cursor;
    });
    try {
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "3"}]})).status).toBe("committed");
    } finally {spy.mockRestore();}
    expect(visited).toContainEqual({col: 1, direct: true});
    expect(visited).toContainEqual({col: 2, direct: false});
    expect(visited).toContainEqual({col: 3, direct: true});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 11});
  } finally {runtime.dispose(); vi.restoreAllMocks();}
});

it.each([1, 2])("keeps the command's maxDependencyEdges decision at limit %i", async maxDependencyEdges => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2024-01-01T00:00:00Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.5);
  const options = {rows: 8, cols: 5, calculationLimits: {maxDependencyEdges}};
  const fast = new WorkbookRuntime(options, () => {}), fallback = new WorkbookRuntime(options, () => {});
  try {
    const setup: Command = {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 0, col: 1, input: "=A1+1"},
      {row: 0, col: 2, input: "2"}, {row: 0, col: 3, input: "=B1+C1"},
    ]};
    expect((await fast.execute(setup)).status).toBe("committed");
    expect((await withoutDirectCursor(() => fallback.execute(setup))).status).toBe("committed");
    compare(fast, fallback);
    const before = [fast.read().state, fallback.read().state];
    const command: Command = {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "2"}, {row: 0, col: 2, input: "=A1+2"},
    ]};
    const first = await fast.execute(command), second = await withoutDirectCursor(() => fallback.execute(command));
    expect([first.status, second.status]).toEqual(maxDependencyEdges === 1 ? ["rejected", "rejected"] : ["committed", "committed"]);
    if (maxDependencyEdges === 1) {
      expect(first).toMatchObject({code: "calculationLimit"});
      expect(second).toMatchObject({code: "calculationLimit"});
      expect(fast.read().state).toBe(before[0]); expect(fallback.read().state).toBe(before[1]);
    }
    compare(fast, fallback);
  } finally {fast.dispose(); fallback.dispose(); vi.restoreAllMocks(); vi.useRealTimers();}
});

it("matches the prior incremental expansion through partial dirtiness, changed formulas, names, tables, sheets, spills, cycles, volatility, history and reload", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2024-01-01T00:00:00Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.5);
  const options = {rows: 40, cols: 18, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const fast = new WorkbookRuntime(options, () => {}), fallback = new WorkbookRuntime(options, () => {});
  const execute = async (command: Command) => {
    const first = await fast.execute(command), second = await withoutDirectCursor(() => fallback.execute(command));
    expect([first.status, second.status]).toEqual(["committed", "committed"]);
    compare(fast, fallback);
    return [first, second] as const;
  };
  try {
    await execute({kind: "name.setFormula", name: "Rate", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=2"});
    await execute({kind: "sheet.create", name: "Inputs"});
    await execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "3"}]});
    await execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 0, col: 2, input: "5"}, {row: 0, col: 3, input: "7"},
      {row: 0, col: 1, input: "=IF(A1,C1,D1)"}, {row: 0, col: 4, input: "=B1+Rate"},
      {row: 0, col: 5, input: "={1,2}"}, {row: 0, col: 7, input: "=G1+B1"},
      {row: 0, col: 8, input: "=SUM(C1:D1)+A1"}, {row: 0, col: 9, input: "=TODAY()+A1"},
      {row: 0, col: 10, input: "=L1"}, {row: 0, col: 11, input: "=K1"},
      {row: 0, col: 12, input: "=ABS(A1)+A2"}, {row: 0, col: 13, input: "=M1+1"},
      {row: 0, col: 14, input: "=Inputs!A1+Rate"}, {row: 1, col: 0, input: "4"},
      {row: 3, col: 0, input: "Amount"}, {row: 3, col: 1, input: "Other"},
      {row: 4, col: 0, input: "5"}, {row: 4, col: 1, input: "1"},
      {row: 5, col: 0, input: "8"}, {row: 5, col: 1, input: "2"},
    ]});
    await execute({kind: "table.create", sheetId, name: "Sales", start: {row: 3, col: 0}, end: {row: 5, col: 1}, hasHeaders: true});
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 15, input: "=SUM(Sales[Amount])+A1"}]});
    const independentStamp = readStoredCell(fast.read().state.calculation.formulaEvaluations[sheetId], 0, 13);
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "11"}]});
    expect(readStoredCell(fast.read().state.calculation.formulaEvaluations[sheetId], 0, 13)).toEqual(independentStamp);
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 7});
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=IF(A1,D1,C1)"}]});
    expect(fast.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 11});
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 6, input: "blocked"}]});
    await execute({kind: "sheet.rename", sheetId: "sheet-2", name: "Data"});
    await execute({kind: "name.setFormula", name: "Rate", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=3"});
    await execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 0, input: "11"}]});
    const inserted = await execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 2, count: 1});
    for (let index = 0; index < 2; index++) {
      const result = inserted[index];
      if (result.status !== "committed") throw Error("Missing history");
      const runtime = index ? fallback : fast;
      const restore = () => runtime.restore(result.commit.history, "undo");
      expect((index ? await withoutDirectCursor(restore) : await restore()).status).toBe("committed");
    }
    compare(fast, fallback);
    for (let index = 0; index < 2; index++) {
      const result = inserted[index];
      if (result.status !== "committed") throw Error("Missing history");
      const runtime = index ? fallback : fast;
      const restore = () => runtime.restore(result.commit.history, "redo");
      expect((index ? await withoutDirectCursor(restore) : await restore()).status).toBe("committed");
    }
    compare(fast, fallback);
    const document = fast.snapshot().document(), reloaded: WorkbookRuntime[] = [];
    try {
      for (const runtime of [fast, fallback]) {
        const loaded = WorkbookRuntime.fromDocument(JSON.parse(JSON.stringify(runtime.snapshot().document())), {...options, resultAgreement: "strict"}, () => {});
        expect(loaded.status).toBe("loaded");
        if (loaded.status === "loaded") {
          reloaded.push(loaded.runtime);
          expect(loaded.runtime.snapshot().document()).toEqual(document);
        }
      }
      expect(reloaded).toHaveLength(2);
      compare(reloaded[0], reloaded[1]);
    } finally {for (const runtime of reloaded) runtime.dispose();}
  } finally {fast.dispose(); fallback.dispose(); vi.restoreAllMocks(); vi.useRealTimers();}
});

it("preserves exact order, edge charges, yields, cancellation and edge-limit decisions with packed reference cursors", async () => {
  const runtime = new WorkbookRuntime({rows: 160, cols: 3}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 0, col: 1, input: "=A1+1"},
      ...Array.from({length: 140}, (_, index) => ({row: index + 1, col: 1, input: "=B1+A1+B1"})),
    ]})).status).toBe("committed");
    const programs = runtime.read().state.calculation.programs[sheetId];
    const locations: FormulaLocation[] = Array.from({length: 141}, (_, index) => ({sheetId, row: index, col: 1})).reverse();
    const locationCodec = new LocationCodec([sheetId]);
    const capture = (direct: boolean, stopAfterYields = Number.POSITIVE_INFINITY, edgeLimit = Number.POSITIVE_INFINITY) => {
      const events: string[] = []; let owner = "", edges = 0, yields = 0;
      const failure = Error("edge limit");
      const plan = planFormulaOrder({locationCodec, locations, aliases: new Map(), resolveSheet: () => undefined,
        references: location => {
          owner = `${location.row}:${location.col}`;
          if (direct) {
            const cursor = programStorage.readStoredDirectReferencesAt(programs, location.row, location.col);
            if (!cursor) throw Error("Expected packed cursor");
            events.push(`references:${owner}:${cursor.length}`);
            return cursor;
          }
          const root = readStoredCell(programs, location.row, location.col);
          if (!root.present) throw Error("Expected formula program");
          const expanded = programStorage.readStoredProgramReferences(root.value);
          if (expanded.kind !== "compiled") throw Error("Expected compiled program");
          events.push(`references:${owner}:${expanded.references.length}`);
          return expanded.references;
        },
        chargeEdge: () => {events.push(`edge:${owner}`); if (++edges > edgeLimit) throw failure;},
      });
      try {
        let step = plan.next();
        while (!step.done) {
          events.push(`yield:${++yields}`);
          if (yields === stopAfterYields) {
            plan.return(undefined as never);
            expect(plan.next().done).toBe(true);
            return {events, edges, yields, order: null, failure: null};
          }
          step = plan.next();
        }
        return {events, edges, yields, order: step.value.order, failure: null};
      } catch (error) {
        expect(plan.next().done).toBe(true);
        return {events, edges, yields, order: null, failure: error};
      } finally {plan.return(undefined as never);}
    };
    const expanded = capture(false), packed = capture(true);
    expect(packed).toEqual(expanded);
    expect(packed.order).toHaveLength(141);
    expect(packed.edges).toBe(140);
    expect(packed.yields).toBeGreaterThan(1);
    expect(capture(true, 2)).toEqual(capture(false, 2));
    const limitedPacked = capture(true, Number.POSITIVE_INFINITY, 50);
    const limitedExpanded = capture(false, Number.POSITIVE_INFINITY, 50);
    expect(limitedPacked.events).toEqual(limitedExpanded.events);
    expect(limitedPacked.edges).toBe(51);
    expect(limitedPacked.failure).toBeInstanceOf(Error);
    expect((limitedPacked.failure as Error).message).toBe("edge limit");
  } finally {runtime.dispose();}
});
