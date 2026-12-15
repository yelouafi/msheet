import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime} from "../index";
import {cellDirectory} from "../internal/cell-store-root";
import {findNumeric} from "../internal/numeric-tree";
import {readStoredCell, readUnobservedStoredCell, storedCellCoordinatesInRange} from "../internal/cell-store";
import {storedProgramPacket} from "../internal/stored-program-root";
import {prepareDocumentFormulaCalculation} from "../prepare-document-formula-calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";

const sheetId = "sheet-1";

it("preserves literal storage when adding the first formula and restores exact versions through history", async () => {
  const runtime = new WorkbookRuntime({rows: 300, cols: 3}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 200}, (_, row) => ({row, col: 0, input: String(row + 1)}))})).status).toBe("committed");
    const before = runtime.read().state, retained = runtime.snapshot();
    const literalColumn = findNumeric(cellDirectory(before.calculation.cells[sheetId]), 0)?.value;
    expect(literalColumn).toBeDefined();
    const held = readStoredCell(before.calculation.cells[sheetId], 31, 0);
    const edit = await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 31, col: 1, input: "=A32+1"}, {row: 63, col: 0, input: "=A63+1"},
    ]});
    if (edit.status !== "committed") throw Error("First formula did not commit");
    const after = runtime.read().state;
    expect(findNumeric(cellDirectory(after.calculation.cells[sheetId]), 0)?.value).toBe(literalColumn);
    expect(readStoredCell(after.calculation.cells[sheetId], 31, 0)).toEqual(held);
    expect(runtime.snapshot().cell(sheetId, {row: 31, col: 1})?.value).toEqual({kind: "number", value: 33});
    expect(runtime.snapshot().cell(sheetId, {row: 63, col: 0})?.input).toBe("=A63+1");
    expect(runtime.snapshot().cell(sheetId, {row: 63, col: 0})?.value).toEqual({kind: "number", value: 64});
    expect(retained.cell(sheetId, {row: 63, col: 0})?.input).toBe("64");
    expect(retained.cell(sheetId, {row: 31, col: 1})).toBeUndefined();
    expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed"); expect(runtime.read().state).toBe(before);
    expect((await runtime.restore(edit.commit.history, "redo")).status).toBe("committed"); expect(runtime.read().state).toBe(after);
    const noop = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 31, col: 1, input: "=A32+1"}]});
    expect(noop.status).toBe("unchanged"); expect(runtime.read().state).toBe(after);
    expect(retained.cell(sheetId, {row: 31, col: 0})?.value).toEqual({kind: "number", value: 32});
  } finally {runtime.dispose();}
});

it("strictly reconstructs the ordinary editor's dense chains, cycles, blocked spills and volatile stamps", async () => {
  const runtime = new WorkbookRuntime({rows: 400, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    // Establish a real previous formula store: this command's result/program
    // projections use the ordinary editors, while strict load starts empty.
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 399, col: 7, input: "=0"}]})).status).toBe("committed");
    const writes = Array.from({length: 300}, (_, row) => [
      {row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}+1`}, {row, col: 2, input: `=B${row + 1}+$A$1`},
    ]).flat();
    writes.push({row: 399, col: 7, input: ""}, {row: 305, col: 1, input: "=1+"},
      {row: 320, col: 3, input: "={10,20}"}, {row: 320, col: 4, input: "blocked"},
      {row: 330, col: 3, input: "={1;2}+D332"}, {row: 340, col: 1, input: "=C341"}, {row: 340, col: 2, input: "=B341"},
      {row: 350, col: 1, input: "=RAND()"}, {row: 350, col: 2, input: "=NOW()"});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes})).status).toBe("committed");
    const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(document,
      {resultAgreement: "strict", formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect(document.sheets[sheetId].cells).toHaveLength(908);
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 299, col: 2})?.value).toEqual({kind: "number", value: 300});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 305, col: 1})?.value).toMatchObject({kind: "error", type: "#NAME?"});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 320, col: 3})?.value).toEqual({kind: "error", type: "#SPILL!"});
      for (const row of [330, 331]) expect(loaded.runtime.snapshot().cell(sheetId, {row, col: 3})?.value).toEqual({kind: "error", type: "#CYCLE!"});
      for (const col of [1, 2]) expect(loaded.runtime.snapshot().cell(sheetId, {row: 340, col})?.value).toEqual({kind: "error", type: "#CYCLE!"});
      const retained = loaded.runtime.snapshot(), changed = await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "10"}]});
      if (changed.status !== "committed") throw Error("Loaded edit did not commit");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 21});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 299, col: 2})?.value).toEqual({kind: "number", value: 310});
      expect(retained.cell(sheetId, {row: 299, col: 2})?.value).toEqual({kind: "number", value: 300});
      expect((await loaded.runtime.restore(changed.commit.history, "undo")).status).toBe("committed");
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect((await loaded.runtime.restore(changed.commit.history, "redo")).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 299, col: 2})?.value).toEqual({kind: "number", value: 310});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("orders and evaluates a full reconstruction without populating program handle caches", async () => {
  const runtime = new WorkbookRuntime({rows: 300, cols: 2}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 300}, (_, row) => [
      {row, col: 0, input: `=${row + 1}`}, {row, col: 1, input: `=A${row + 1}+1`},
    ]).flat()})).status).toBe("committed");
    const captured = runtime.read().state;
    const prepared = prepareDocumentFormulaCalculation(captured, createFormulaEnvironment([]), DEFAULT_CALCULATION_LIMITS,
      createCommandBudget(DEFAULT_CALCULATION_LIMITS), captured.calculation.formulaEvaluations);
    if (prepared.status !== "prepared") throw Error(`Unexpected ${prepared.status}`);
    const programs = prepared.state.calculation.programs[sheetId], blocks = new Set<object>();
    const coordinates = [...storedCellCoordinatesInRange(programs, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)];
    expect(coordinates).toHaveLength(600);
    for (const [row, col] of coordinates) {
      const stored = readUnobservedStoredCell(programs, row, col);
      if (!stored.present) throw Error("Missing private program");
      const {block} = storedProgramPacket(stored.value) as {block: {handles: WeakRef<object>[]}};
      blocks.add(block); expect(block.handles).toHaveLength(0);
    }
    expect(blocks.size).toBe(10);
    expect(readStoredCell(prepared.state.calculation.cells[sheetId], 299, 1)).toEqual({present: true, value: {value: {kind: "number", value: 301}}});
    expect(runtime.read().state).toBe(captured);
  } finally {runtime.dispose();}
});

it("keeps ordinary stable program handles for incremental calculations with previous formulas", async () => {
  const runtime = new WorkbookRuntime({rows: 4, cols: 2}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "10"}, {row: 0, col: 1, input: "=A1+1"},
    ]})).status).toBe("committed");
    const programs = runtime.read().state.calculation.programs[sheetId], initial = readUnobservedStoredCell(programs, 0, 1);
    if (!initial.present) throw Error("Missing initial formula");
    const {block} = storedProgramPacket(initial.value) as {block: {handles: WeakRef<object>[]}};
    expect(block.handles).toHaveLength(0);
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "20"}]})).status).toBe("committed");
    expect(runtime.read().state.calculation.programs[sheetId]).toBe(programs);
    const retained = block.handles[0]?.deref(), ordinary = readStoredCell(programs, 0, 1);
    expect(retained).toBeDefined(); expect(block.handles).toHaveLength(1);
    if (!ordinary.present) throw Error("Missing retained formula");
    expect(ordinary.value).toBe(retained);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 21});
  } finally {runtime.dispose();}
});
