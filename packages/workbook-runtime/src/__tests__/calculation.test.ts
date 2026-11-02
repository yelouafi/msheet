import { FORMULA_FUNCTION_PACK as logical } from "@msheet/formula-pack-logical";
import { FORMULA_FUNCTION_PACK as reference } from "@msheet/formula-pack-reference";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { describe, expect, it, vi } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { inaccessibleFormulaResult } from "./helpers/inaccessible-formula-result";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { strictReload } from "./helpers/strict-reload";

function create(formulaFunctionPacks: readonly FormulaFunctionPack[] = []) {
  return new WorkbookRuntime({ rows: 4, cols: 4, formulaFunctionPacks }, () => {});
}
function value(runtime: WorkbookRuntime, row: number, col: number) {
  const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], row, col);
  return cell.present ? cell.value.value : null;
}
function write(runtime: WorkbookRuntime, writes: { row: number; col: number; input: string }[]) {
  return runtime.execute({ kind: "cells.write", sheetId: "sheet-1", writes });
}

describe("atomic calculation preparation", () => {
  it("publishes inputs and transitive calculations together", async () => {
    const runtime = create();
    const observed: unknown[] = [];
    runtime.subscribe(() => observed.push([value(runtime, 0, 0), value(runtime, 0, 1), value(runtime, 0, 2)]));
    await write(runtime, [
      { row: 0, col: 0, input: "2" }, { row: 0, col: 1, input: "=A1*3" }, { row: 0, col: 2, input: "=B1+1" },
    ]);
    const before = runtime.read();
    await write(runtime, [{ row: 0, col: 0, input: "4" }]);
    expect(observed).toEqual([
      [{ kind: "number", value: 2 }, { kind: "number", value: 6 }, { kind: "number", value: 7 }],
      [{ kind: "number", value: 4 }, { kind: "number", value: 12 }, { kind: "number", value: 13 }],
    ]);
    const retained = readStoredCell<CalculatedCell>(before.state.calculation.cells["sheet-1"], 0, 2);
    expect(retained.present && retained.value.value).toEqual({ kind: "number", value: 7 });
  });

  it("replaces formula dependencies and recovers from cycles", async () => {
    const runtime = create();
    await write(runtime, [{ row: 0, col: 0, input: "=B1" }, { row: 0, col: 1, input: "=A1" }]);
    expect(value(runtime, 0, 0)).toMatchObject({ kind: "error", type: "#CYCLE!" });
    await write(runtime, [{ row: 0, col: 0, input: "5" }]);
    expect(value(runtime, 0, 1)).toEqual({ kind: "number", value: 5 });
    await write(runtime, [{ row: 0, col: 1, input: "=C1+1" }, { row: 0, col: 2, input: "7" }]);
    await write(runtime, [{ row: 0, col: 0, input: "9" }]);
    expect(value(runtime, 0, 1)).toEqual({ kind: "number", value: 8 });
  });

  it("stores parse and evaluation errors as immutable data", async () => {
    const runtime = create();
    await write(runtime, [{ row: 0, col: 0, input: "=1+" }, { row: 0, col: 1, input: "=1/0" }]);
    expect(value(runtime, 0, 0)).toMatchObject({ kind: "error", type: "#NAME?" });
    expect(value(runtime, 0, 1)).toMatchObject({ kind: "error", type: "#DIV/0!" });
    expect(Reflect.set(value(runtime, 0, 1) as object, "type", "changed")).toBe(false);
  });

  it("projects arrays, resolves new spill dependencies, and clears removed children", async () => {
    const runtime = create();
    await write(runtime, [
      { row: 0, col: 0, input: "=B3+1" }, { row: 2, col: 0, input: "={4,5;6,7}" },
    ]);
    expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 6 });
    expect(value(runtime, 3, 1)).toEqual({ kind: "number", value: 7 });
    const initial = runtime.snapshot().document();
    const blocked = await write(runtime, [{ row: 2, col: 1, input: "99" }]);
    expect(blocked.status).toBe("committed");
    if (blocked.status !== "committed") throw new Error("Expected direct spill blocker");
    expect(value(runtime, 2, 0)).toMatchObject({kind: "error", type: "#SPILL!"});
    expect(value(runtime, 2, 1)).toEqual({kind: "number", value: 99});
    expect(value(runtime, 0, 0)).toEqual({kind: "number", value: 100});
    expect(value(runtime, 3, 1)).toBeNull();
    await runtime.restore(blocked.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(initial);
    await write(runtime, [{ row: 2, col: 0, input: "8" }]);
    expect(value(runtime, 3, 1)).toBeNull();
    expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 1 });
  });

  it("rejects spill collisions and expands grid dimensions with a valid projection", async () => {
    const runtime = create();
    await write(runtime, [{ row: 0, col: 1, input: "block" }, { row: 0, col: 0, input: "={1,2}" }]);
    expect(value(runtime, 0, 0)).toMatchObject({ kind: "error", type: "#SPILL!" });
    expect(value(runtime, 0, 1)).toBe("block");
    await write(runtime, [{ row: 3, col: 3, input: "={1,2;3,4}" }]);
    expect(runtime.read().state.document.sheets["sheet-1"].gridRows).toBe(5);
    expect(runtime.read().state.document.sheets["sheet-1"].gridCols).toBe(5);
    expect(value(runtime, 4, 4)).toEqual({ kind: "number", value: 4 });
  });

  it("does not publish any authored changes when host result access fails", async () => {
    const runtime = create([{ functions: [{
      id: "badarray", canonicalName: "BADARRAY", category: "test",
      impl: inaccessibleFormulaResult,
    }] }]);
    const before = runtime.read();
    const listener = vi.fn(); runtime.subscribe(listener);
    await expect(write(runtime, [{ row: 0, col: 0, input: "partial" }, { row: 0, col: 1, input: "=BADARRAY()" }])).rejects.toThrow("Host result unavailable");
    expect(runtime.read()).toBe(before);
    expect(listener).not.toHaveBeenCalled();
    expect((await write(runtime, [{ row: 0, col: 0, input: "later" }])).status).toBe("committed");
  });

  it("restores calculated values exactly without rerunning implementations", async () => {
    let calls = 0;
    const runtime = create([{ functions: [{
      id: "counter", canonicalName: "COUNTER", category: "test", volatile: true,
      impl: () => ({ kind: "number", value: ++calls }),
    }] }]);
    const first = await write(runtime, [{ row: 0, col: 0, input: "=COUNTER()" }]);
    const second = await write(runtime, [{ row: 0, col: 1, input: "2" }]);
    if (first.status !== "committed" || second.status !== "committed") throw Error("Expected commits");
    expect(calls).toBe(2);
    await runtime.restore(second.commit.history, "undo");
    expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 1 });
    await runtime.restore(second.commit.history, "redo");
    expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 2 });
    expect(calls).toBe(2);
  });

  it("owns the registry capability and captures caller function definitions", async () => {
    let attempts = 0;
    const definition: NonNullable<FormulaFunctionPack["functions"]>[number] = {
      id: "owned", canonicalName: "OWNED", category: "test",
      impl: (_args, context) => {
        attempts++;
        expect(Object.getPrototypeOf(context.functionRegistry)).toBeNull();
        expect(Reflect.set(context.functionRegistry!, "getFunctionDefinition", () => undefined)).toBe(false);
        return { kind: "number", value: 7 };
      },
    };
    const runtime = create([{ functions: [definition] }]);
    Object.assign(definition, { impl: () => ({ kind: "number", value: 99 }) });
    await write(runtime, [{ row: 0, col: 0, input: "=OWNED()" }]);
    expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 7 });
    expect(attempts).toBe(1);
  });

  it("clears bare cells without leaving authored ghosts, while recalculating dependents", async () => {
    const runtime = create();
    expect((await write(runtime, [{ row: 0, col: 0, input: "" }])).status).toBe("unchanged");
    await write(runtime, [{ row: 0, col: 0, input: "2" }, { row: 0, col: 1, input: "=A1+1" }]);
    await write(runtime, [{ row: 0, col: 0, input: "" }]);
    expect(readStoredCell(runtime.read().state.document.sheets["sheet-1"].cells, 0, 0).present).toBe(false);
    expect(value(runtime, 0, 1)).toEqual({ kind: "number", value: 1 });
  });

  it("matches an independent arithmetic model through a seeded dependency timeline", async () => {
    const runtime = create();
    const formulas = Array.from({ length: 16 }, (_, index) => ({
      row: index + 1, col: 0, input: `=A${index + 1}+${index + 1}`,
    }));
    await write(runtime, [{ row: 0, col: 0, input: "0" }, ...formulas]);
    let seed = 21;
    const retained = [];
    for (let edit = 0; edit < 40; edit++) {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      const number = seed % 100;
      await write(runtime, [{ row: 0, col: 0, input: String(number) }]);
      let expected = number;
      for (let row = 1; row <= 16; row++) {
        expected += row;
        expect(value(runtime, row, 0)).toEqual({ kind: "number", value: expected });
      }
      retained.push({ version: runtime.read(), expected });
    }
    for (const { version, expected } of retained) {
      const cell = readStoredCell<CalculatedCell>(version.state.calculation.cells["sheet-1"], 16, 0);
      expect(cell.present && cell.value.value).toEqual({ kind: "number", value: expected });
    }
  });
});

describe("calculation ordering and resource limits", () => {
  it("evaluates a reversed 15,000-cell chain without exhausting the call stack", async () => {
    const runtime = create();
    const count = 15_000;
    const result = await write(runtime, Array.from({ length: count }, (_, row) => ({
      row, col: 0, input: row === count - 1 ? "1" : `=A${row + 2}+1`,
    })));
    expect(result.status).toBe("committed");
    expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: count });
  }, 20_000);

  it("does not turn references in an unused branch into a calculation cycle", async () => {
    const runtime = create([logical]);
    await write(runtime, [{ row: 0, col: 0, input: "=IF(FALSE,A1,7)" }]);
    expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 7 });
  });

  it.each([
    [{ maxCellReads: 2 }, ["=SUM(A2:A4)", "1", "2", "3"]],
    [{ maxArrayCells: 2 }, ["={1;2;3}"]],
    [{ maxArrayCells: 2 }, ["=SUM(A2:A4)", "1", "2", "3"]],
  ])("commits a command whose formula exceeds a per-formula limit as #CALC!, never partial state: %j", async (calculationLimits, inputs) => {
    const packs = [reference, aggregates];
    const runtime = new WorkbookRuntime({ calculationLimits, formulaFunctionPacks: packs }, () => {});
    const result = await write(runtime, inputs.map((input, row) => ({ row, col: 0, input })));
    expect(result.status).toBe("committed");
    expect(value(runtime, 0, 0)).toMatchObject({ kind: "error", type: "#CALC!" });
    const reloaded = strictReload(runtime, { calculationLimits, formulaFunctionPacks: packs }, [{ sheetId: "sheet-1", row: 0, col: 0 }]);
    expect(reloaded.report).toMatchObject({ resourceErrors: 1, changedCells: 0 });
    expect(reloaded.values).toEqual([{ kind: "error", type: "#CALC!" }]);
    expect((await write(runtime, [{ row: 0, col: 0, input: "5" }])).status).toBe("committed");
    expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 5 });
  });

  it.each([
    // The static dependency ordering of ONE formula (five formula precedents, limit two) rejects the command, as it rejects a load.
    [{ maxDependencyEdges: 2 }, ["=SUM(A2:A6)", "=1", "=1", "=1", "=1", "=1"]],
    // maxDynamicDepth spans formulas, so it is a command-level limit too.
    [{ maxDynamicDepth: 2 }, ['=INDIRECT("A2")', '=INDIRECT("A3")', "=1"]],
  ])("rejects a command over a limit that is not a formula's result without publishing partial state: %j", async (calculationLimits, inputs) => {
    const runtime = new WorkbookRuntime({ calculationLimits, formulaFunctionPacks: [reference, aggregates] }, () => {});
    const before = runtime.read();
    const listener = vi.fn();
    runtime.subscribe(listener);
    const result = await write(runtime, inputs.map((input, row) => ({ row, col: 0, input })));
    expect(result).toMatchObject({ status: "rejected", code: "calculationLimit" });
    expect(runtime.read()).toBe(before);
    expect(listener).not.toHaveBeenCalled();
    expect((await write(runtime, [{ row: 0, col: 0, input: "5" }])).status).toBe("committed");
    expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 5 });
  });

  it("captures validated limits independently of the caller's options", async () => {
    expect(() => new WorkbookRuntime({ calculationLimits: { maxCellReads: 0 } }, () => {})).toThrow("positive safe integer");
    const calculationLimits = { maxCellReads: 1 };
    const runtime = new WorkbookRuntime({ calculationLimits }, () => {});
    calculationLimits.maxCellReads = 100;
    expect((await write(runtime, [{ row: 0, col: 0, input: "=A2+A3" }])).status).toBe("committed");
    expect(value(runtime, 0, 0)).toMatchObject({ kind: "error", type: "#CALC!" });
  });
});

it("propagates a cycle through a formula's own spill child", async () => {
  const runtime = create();
  expect((await write(runtime, [{ row: 0, col: 0, input: "={1,1}+B1" }])).status).toBe("committed");
  expect(value(runtime, 0, 0)).toMatchObject({ kind: "error", type: "#CYCLE!" });
  // Owner decision Q2: the cycle keeps its A1:B1 geometry and every cell of it is #CYCLE!.
  expect(value(runtime, 0, 1)).toMatchObject({ kind: "error", type: "#CYCLE!" });
  expect((await write(runtime, [{ row: 0, col: 0, input: "={2,3}" }])).status).toBe("committed");
  expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 2 });
  expect(value(runtime, 0, 1)).toEqual({ kind: "number", value: 3 });
});

it("marks every evaluated cycle participant while allowing a downstream error handler", async () => {
  const runtime = create([logical]);
  await write(runtime, [
    { row: 0, col: 0, input: "={1,1}+C1" },
    { row: 0, col: 2, input: "=B1+1" },
    { row: 0, col: 3, input: "=IFERROR(C1,9)" },
  ]);
  expect(value(runtime, 0, 0)).toMatchObject({ kind: "error", type: "#CYCLE!" });
  expect(value(runtime, 0, 2)).toMatchObject({ kind: "error", type: "#CYCLE!" });
  expect(value(runtime, 0, 3)).toEqual({ kind: "number", value: 9 });
  // Owner decision Q2: the member keeps its A1:B1 spill, so B1 is #CYCLE! instead of blank.
  expect(value(runtime, 0, 1)).toMatchObject({ kind: "error", type: "#CYCLE!" });
  await write(runtime, [{ row: 0, col: 2, input: "4" }]);
  expect(value(runtime, 0, 0)).toEqual({ kind: "number", value: 5 });
  expect(value(runtime, 0, 1)).toEqual({ kind: "number", value: 5 });
  expect(value(runtime, 0, 3)).toEqual({ kind: "number", value: 4 });
});
