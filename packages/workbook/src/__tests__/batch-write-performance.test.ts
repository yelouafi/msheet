import { describe, expect, it, vi } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { WorkbookKernel } from "../WorkbookKernel";
import {
  PREPARED_CELL_INPUT_KIND,
  type PreparedCellInputBatch,
} from "../prepared-cell-input";

function createPreparedBatch(
  inputs: string[],
  kinds: number[],
): PreparedCellInputBatch {
  const inputDictionary = [""];
  const inputIndexByValue = new Map<string, number>([["", 0]]);
  const inputIndexes = Uint32Array.from(inputs.map((input) => {
    const existingIndex = inputIndexByValue.get(input);
    if (existingIndex !== undefined) return existingIndex;
    const index = inputDictionary.length;
    inputDictionary.push(input);
    inputIndexByValue.set(input, index);
    return index;
  }));
  return {
    columnCount: inputs.length,
    formats: {},
    fractionDigits: new Uint16Array(inputs.length),
    inputDictionary,
    inputIndexes,
    kinds: Uint8Array.from(kinds),
    numericValues: new Float64Array(inputs.length),
    rowLengths: Uint32Array.from([inputs.length]),
    sourceFlags: new Uint8Array(inputs.length),
    temporalKinds: new Uint8Array(inputs.length),
  };
}

describe("batch cell-write parsing", () => {
  it("parses repeated unformatted inputs once per large transaction", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const parseSpy = vi.spyOn(WorkbookKernel.prototype, "parseCellInput");

    expect(engine.writeCells(Array.from({ length: 128 }, (_, row) => ({
      kind: "input" as const,
      sheetId,
      row,
      col: 0,
      input: "25%",
    })), { formulaPlan: "rebuild" })).toEqual({ ok: true });

    expect(parseSpy).toHaveBeenCalledTimes(1);
    const first = engine.getState().sheets[sheetId]!.cells["0,0"]!;
    const second = engine.getState().sheets[sheetId]!.cells["1,0"]!;
    expect(first).not.toBe(second);
    expect(first.source).not.toBe(second.source);
    expect(first.format).not.toBe(second.format);
    expect(first).toMatchObject({
      input: "25%",
      source: { kind: "number", isPercent: true },
      value: { kind: "number", value: 0.25 },
    });
    parseSpy.mockRestore();
  });

  it("keeps user and canonical formula parsing in separate cache lanes", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const parseSpy = vi.spyOn(WorkbookKernel.prototype, "parseCellInput");

    expect(engine.writeCells(Array.from({ length: 64 }, (_, row) => ({
      kind: "input" as const,
      sheetId,
      row,
      col: 0,
      input: "=1+2",
      formulaMode: row % 2 === 0 ? "user" as const : "canonical" as const,
    })), { formulaPlan: "rebuild" })).toEqual({ ok: true });

    expect(parseSpy).toHaveBeenCalledTimes(2);
    expect(engine.getCellData(sheetId, 0, 0)?.value)
      .toMatchObject({ kind: "number", value: 3 });
    expect(engine.getCellData(sheetId, 1, 0)?.value)
      .toMatchObject({ kind: "number", value: 3 });
    parseSpy.mockRestore();
  });

  it("removes unformatted cells and rebuilds formulas once for a large clear", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const coords = Array.from({ length: 128 }, (_, row) => ({ row, col: 0 }));
    engine.writeCells(coords.map(({ row, col }) => ({
      kind: "input" as const,
      sheetId,
      row,
      col,
      input: "Repeated value",
    })), { formulaPlan: "rebuild" });
    const formulaSyncSpy = vi.spyOn(WorkbookKernel.prototype, "syncFormulaPlanCell");
    let notifications = 0;
    engine.subscribe(() => {
      notifications += 1;
    });

    expect(engine.clearCells(sheetId, coords)).toEqual({ ok: true });

    expect(Object.keys(engine.getState().sheets[sheetId]!.cells)).toHaveLength(0);
    expect(formulaSyncSpy).not.toHaveBeenCalled();
    expect(notifications).toBe(1);
  });

  it("retains formatting while clearing stored input", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "Value",
      format: { bold: true },
    }]);

    expect(engine.clearCells(sheetId, [{ row: 0, col: 0 }]))
      .toEqual({ ok: true });
    expect(engine.getState().sheets[sheetId]!.cells["0,0"]).toEqual({
      input: "",
      value: null,
      format: { bold: true },
    });
  });

  it("stages a prepared batch without publishing partial workbook state", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 1, cols: 1 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const batch = createPreparedBatch(
      ["Alpha", "0.25", "TRUE", "=B1*4"],
      [
        PREPARED_CELL_INPUT_KIND.text,
        PREPARED_CELL_INPUT_KIND.number,
        PREPARED_CELL_INPUT_KIND.boolean,
        PREPARED_CELL_INPUT_KIND.formula,
      ],
    );
    batch.numericValues[1] = 0.25;
    batch.fractionDigits[1] = 2;
    batch.sourceFlags[2] = 1;
    const task = engine.createPreparedCellInputBatchTask(
      sheetId,
      { row: 0, col: 0 },
      batch,
    );

    expect(task.prepareNext(2)).toBe(false);
    expect(engine.getState().sheets[sheetId]!.cells).toEqual({});
    expect(task.prepareNext(2)).toBe(true);
    expect(engine.getState().sheets[sheetId]!.cells).toEqual({});

    expect(task.commit()).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)?.value).toBe("Alpha");
    expect(engine.getCellData(sheetId, 0, 1)?.value)
      .toEqual({ kind: "number", value: 0.25 });
    expect(engine.getCellData(sheetId, 0, 2)?.value).toBe(true);
    expect(engine.getCellData(sheetId, 0, 3)?.value)
      .toEqual({ kind: "number", value: 1 });
    expect(engine.getSheetGridSize(sheetId)).toEqual({ rows: 1, cols: 4 });
  });

  it("owns retained batch inputs across task creation, chunked preparation, and commit", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 1, cols: 1 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const start = { row: 2, col: 1 };
    const batch: PreparedCellInputBatch = {
      columnCount: 2,
      formats: { 2: { bold: true }, 3: { italic: true } },
      fractionDigits: Uint16Array.from([0, 0, 2, 0]),
      inputDictionary: ["", "Alpha", "TRUE", "0.25", "12:00"],
      inputIndexes: Uint32Array.from([1, 2, 3, 4]),
      kinds: Uint8Array.from([
        PREPARED_CELL_INPUT_KIND.text,
        PREPARED_CELL_INPUT_KIND.boolean,
        PREPARED_CELL_INPUT_KIND.number,
        PREPARED_CELL_INPUT_KIND.temporal,
      ]),
      numericValues: Float64Array.from([0, 0, 0.25, 0.5]),
      rowLengths: Uint32Array.from([2, 2]),
      sourceFlags: Uint8Array.from([0, 1, 1, 0]),
      temporalKinds: Uint8Array.from([0, 0, 0, 2]),
    };
    const task = engine.createPreparedCellInputBatchTask(sheetId, start, batch);

    expect(task.prepareNext(2)).toBe(false);
    expect(engine.getState().sheets[sheetId]!.cells).toEqual({});

    start.row = 6;
    start.col = 6;
    batch.columnCount = 1;
    batch.formats[2]!.bold = false;
    batch.formats[3]!.italic = false;
    batch.fractionDigits.fill(0);
    batch.inputDictionary.fill("hostile");
    batch.inputIndexes.fill(0);
    batch.kinds.fill(PREPARED_CELL_INPUT_KIND.blank);
    batch.numericValues.fill(99);
    batch.rowLengths.fill(0);
    batch.sourceFlags.fill(0);
    batch.temporalKinds.fill(0);

    expect(task.prepareNext(1)).toBe(false);
    expect(task.commit()).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 2, 1)).toMatchObject({
      input: "Alpha",
      value: "Alpha",
    });
    expect(engine.getCellData(sheetId, 2, 2)).toMatchObject({
      input: "TRUE",
      value: true,
    });
    expect(engine.getCellData(sheetId, 3, 1)).toMatchObject({
      input: "0.25",
      value: { kind: "number", value: 0.25 },
      source: { kind: "number", fractionDigits: 2, isPercent: true },
      format: { bold: true },
    });
    expect(engine.getCellData(sheetId, 3, 2)).toMatchObject({
      input: "12:00",
      value: { kind: "number", value: 0.5 },
      source: { kind: "temporal", temporalKind: "time" },
      format: { italic: true },
    });
    expect(engine.getCellData(sheetId, 6, 6)).toBeUndefined();
    expect(engine.getSheetGridSize(sheetId)).toEqual({ rows: 4, cols: 3 });
  });

  it("validates a retained prepared batch before creating a task", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const batch = createPreparedBatch(
      ["Alpha"],
      [PREPARED_CELL_INPUT_KIND.text],
    );
    batch.inputIndexes = new Uint32Array(0);
    const revision = engine.getRuntimeRevision();

    expect(() => engine.createPreparedCellInputBatchTask(
      sheetId,
      { row: 0, col: 0 },
      batch,
    )).toThrow(/inputIndexes length/);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(engine.getState().sheets[sheetId]!.cells).toEqual({});
  });

  it("applies the task creator's canonical validation to the direct prepared writer", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);

    for (const write of [
      (batch: PreparedCellInputBatch) => engine.createPreparedCellInputBatchTask(
        sheetId,
        { row: 0, col: 0 },
        batch,
      ),
      (batch: PreparedCellInputBatch) => engine.writePreparedCellInputBatch(
        sheetId,
        { row: 0, col: 0 },
        batch,
      ),
    ]) {
      const malformedIndexes = createPreparedBatch(
        ["Alpha"],
        [PREPARED_CELL_INPUT_KIND.text],
      );
      malformedIndexes.inputIndexes = new Uint32Array(0);
      expect(() => write(malformedIndexes)).toThrow(/inputIndexes length/);

      const malformedRows = createPreparedBatch(
        ["Alpha"],
        [PREPARED_CELL_INPUT_KIND.text],
      );
      malformedRows.rowLengths[0] = 2;
      expect(() => write(malformedRows)).toThrow(/row length exceeds columnCount/);
    }

    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(engine.getState().sheets[sheetId]!.cells).toEqual({});
    expect(listener).not.toHaveBeenCalled();
  });

  it("skips formula rebuilding for a formula-free prepared batch", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const rebuildSpy = vi.spyOn(WorkbookKernel.prototype, "rebuildFormulaPlan");
    const batch = createPreparedBatch(
      ["North", "South"],
      [PREPARED_CELL_INPUT_KIND.text, PREPARED_CELL_INPUT_KIND.text],
    );

    expect(engine.writePreparedCellInputBatch(
      sheetId,
      { row: 0, col: 0 },
      batch,
    )).toEqual({ ok: true });

    expect(rebuildSpy).not.toHaveBeenCalled();
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("South");
  });

  it("clears destination hyperlinks on the semantic prepared-paste fallback", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Repeated value");
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://stale.example",
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 5, col: 5 }, end: { row: 5, col: 5 } }],
      source: { kind: "literal", values: ["unrelated"] },
    });
    const batch = createPreparedBatch(
      ["Repeated value"],
      [PREPARED_CELL_INPUT_KIND.text],
    );

    expect(engine.writePreparedCellInputBatch(
      sheetId,
      { row: 0, col: 0 },
      batch,
    )).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Repeated value",
      value: "Repeated value",
    });
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toBeUndefined();
  });

  it("preserves cells outside the staged range and recalculates their formulas", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 1, 0, "=B1*2");
    const batch = createPreparedBatch(
      ["0.25"],
      [PREPARED_CELL_INPUT_KIND.number],
    );
    batch.numericValues[0] = 0.25;
    batch.fractionDigits[0] = 2;
    const task = engine.createPreparedCellInputBatchTask(
      sheetId,
      { row: 0, col: 1 },
      batch,
    );

    expect(task.prepareNext(1)).toBe(true);
    expect(task.commit()).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 0, 1)?.value)
      .toEqual({ kind: "number", value: 0.25 });
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("=B1*2");
    expect(engine.getCellData(sheetId, 1, 0)?.value)
      .toEqual({ kind: "number", value: 0.5 });
  });
});
