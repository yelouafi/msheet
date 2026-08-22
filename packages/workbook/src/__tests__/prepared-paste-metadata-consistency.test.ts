import { describe, expect, it } from "vitest";
import type { CellCommentThread } from "@msheet/core/types";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import {
  PREPARED_CELL_INPUT_KIND,
  type PreparedCellInputBatch,
} from "../prepared-cell-input";

const THREAD: CellCommentThread = {
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
  }],
  comments: [{
    id: "22222222-2222-4222-8222-222222222222",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-21T10:00:00.000Z",
    text: "Destination comment",
  }],
};

function createPreparedBatch(input: string, kind: number): PreparedCellInputBatch {
  return {
    columnCount: 1,
    formats: {},
    fractionDigits: new Uint16Array(1),
    inputDictionary: ["", input],
    inputIndexes: Uint32Array.from([1]),
    kinds: Uint8Array.from([kind]),
    numericValues: new Float64Array(1),
    rowLengths: Uint32Array.from([1]),
    sourceFlags: new Uint8Array(1),
    temporalKinds: new Uint8Array(1),
  };
}

function commitPreparedReplacement(
  forceSemanticFallback: boolean,
  input: string,
  kind: number,
) {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
  const sheetId = engine.getState().sheetOrder[0]!;
  expect(engine.writeCells([{
    kind: "input",
    sheetId,
    row: 0,
    col: 0,
    input: "old",
    hyperlink: { kind: "external", target: "https://stale.example.test" },
    note: { author: "Ada", text: "Destination note" },
    commentThread: THREAD,
  }])).toEqual({ ok: true });

  if (forceSemanticFallback) {
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 7, col: 7 }, end: { row: 7, col: 7 } }],
      values: ["unrelated"],
    })).not.toBeNull();
  }

  expect(engine.writePreparedCellInputBatch(
    sheetId,
    { row: 0, col: 0 },
    createPreparedBatch(input, kind),
  )).toEqual({ ok: true });
  return engine.getCellData(sheetId, 0, 0);
}

describe("prepared paste metadata consistency", () => {
  it.each([
    ["literal", "replacement", PREPARED_CELL_INPUT_KIND.text],
    ["formula", "=1+1", PREPARED_CELL_INPUT_KIND.formula],
  ] as const)("clears destination metadata on both %s replacement paths", (_, input, kind) => {
    const fastPath = commitPreparedReplacement(false, input, kind);
    const semanticFallback = commitPreparedReplacement(true, input, kind);

    expect(semanticFallback).toEqual(fastPath);
    expect(fastPath).toMatchObject({ input });
    expect(fastPath?.hyperlink).toBeUndefined();
    expect(fastPath?.note).toBeUndefined();
    expect(fastPath?.commentThread).toBeUndefined();
  });
});
