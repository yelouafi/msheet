import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import { storeValue } from "../model/value";

// The legacy engine is a test oracle only. Explicit expectations elsewhere
// remain authoritative where the rewrite intentionally fixes legacy behavior.
const cases = [
  "=SUM(A1:A3)", "=AVERAGE(A1:A3)", "=COUNT(A1:A3)", "=MAX(A1:A3)-MIN(A1:A3)",
  "=SUMIF(A1:A3,\">2\")", "=IF(A1>2,A2,A3)", "=IFERROR(1/0,7)", "=AND(A1>0,A2>0)",
  "=ROUND(A1/3,2)", "=ABS(-A1)", "=MOD(A2,3)", "=POWER(A1,2)",
  '=LEFT("hello",A1)', '=TEXTJOIN("-",TRUE,A1:A3)', "=LEN(A1)",
  "=INDEX(A1:A3,2)", "=MATCH(A2,A1:A3,0)", '=INDIRECT("A2")', "=OFFSET(A1,1,0)",
  '=DATE(2024,2,29)', '=YEAR(DATE(2024,2,29))', '=ISNUMBER(A1)',
  "=FORMULATEXT(B1)", "=ISFORMULA(B1)", "=ISFORMULA(A1)",
  "=SEQUENCE(2,2,A1)", "=TRANSPOSE(A1:A3)", "=SORT(A1:A3,1,-1)",
];

describe("formula compatibility with existing workbook behavior", () => {
  it.each(cases)("matches values and spill shape for %s", async formula => {
    const legacy = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 10,
      includeDefaultFormulaFunctionPacks: false, formulaFunctionPacks: FORMULA_FUNCTION_PACKS });
    const sheetId = legacy.getState().sheetOrder[0];
    const runtime = new WorkbookRuntime({ rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS }, () => {});
    const writes = [
      { row: 0, col: 0, input: "2" }, { row: 1, col: 0, input: "5" },
      { row: 2, col: 0, input: "3" }, { row: 0, col: 1, input: "=A1+1" },
      { row: 0, col: 3, input: formula },
    ];
    for (const write of writes) expect(legacy.setCellInput(sheetId, write.row, write.col, write.input).ok).toBe(true);
    expect((await runtime.execute({ kind: "cells.write", sheetId: "sheet-1", writes })).status).toBe("committed");
    for (let row = 0; row < 4; row++) for (let col = 3; col < 6; col++) {
      const oldCell = legacy.getCellData(sheetId, row, col);
      const newCell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], row, col);
      expect(newCell.present ? newCell.value.value : null).toEqual(storeValue(oldCell?.value ?? null));
      expect(newCell.present ? newCell.value.spill : undefined).toEqual(oldCell?.spill);
    }
  });
});


it("tracks input dependencies even when the calculated value stays equal, including history", async () => {
  const runtime = new WorkbookRuntime({ formulaFunctionPacks: FORMULA_FUNCTION_PACKS }, () => {});
  const write = (writes: {row: number; col: number; input: string}[]) => runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes});
  const value = (col: number) => {
    const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], 0, col);
    return cell.present ? cell.value.value : null;
  };
  await write([{ row: 0, col: 0, input: "=1+1" }, { row: 0, col: 1, input: "=FORMULATEXT(A1)" },
    { row: 0, col: 2, input: "=ISFORMULA(A1)" }]);
  const retained = runtime.read();
  const changed = await write([{ row: 0, col: 0, input: "=2" }]);
  expect(value(0)).toEqual({ kind: "number", value: 2 });
  expect(value(1)).toBe("=2");
  expect(value(2)).toBe(true);
  if (changed.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(changed.commit.history, "undo");
  expect(runtime.read().state).toBe(retained.state);
  expect(value(1)).toBe("=1+1");
  await runtime.restore(changed.commit.history, "redo");
  await write([{ row: 0, col: 0, input: "2" }]);
  expect(value(0)).toEqual({ kind: "number", value: 2 });
  expect(value(1)).toMatchObject({kind: "error", type: "#N/A"});
  expect(value(2)).toBe(false);
});
