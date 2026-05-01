import { describe, expect, it } from "vitest";
import type { CellValue } from "@msheet/core/types";
import { SpreadsheetError, ErrorType } from "@msheet/core/errors";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import {
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";

function createMinimalWorkbook() {
  return new SpreadsheetEngine({
    persistence: null,
    rows: 5,
    cols: 5,
    includeDefaultFormulaFunctionPacks: false,
  });
}

function firstSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0];
}

function unwrapCellValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  value = materializeFormulaResult(value);
  return isNumericValue(value) ? numericToApproxNumber(value) : value;
}

describe("minimal workbook package", () => {
  it("runs core workbook formulas without optional function packs", () => {
    const engine = createMinimalWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 0, 1, "3");
    engine.setCellInput(sheetId, 0, 2, "=A1+B1");

    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 2)?.value ?? null)).toBe(5);
  });

  it("does not include standard formula packs unless composed in", () => {
    const engine = createMinimalWorkbook();
    const sheetId = firstSheetId(engine);

    engine.setCellInput(sheetId, 0, 0, "=SUM(1,2)");

    const value = engine.getCellData(sheetId, 0, 0)?.value;
    expect(value).toBeInstanceOf(SpreadsheetError);
    expect((value as SpreadsheetError).type).toBe(ErrorType.NAME);
  });

  it("stores conditional format rules without the standard evaluator pack", () => {
    const engine = createMinimalWorkbook();
    const sheetId = firstSheetId(engine);

    const ruleId = engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: 5,
      },
      format: { bgColor: "#fce8e6" },
    });

    expect(ruleId).toBe("cf-1");
    expect(engine.getState().sheets[sheetId].conditionalFormats).toEqual([
      {
        id: "cf-1",
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
        priority: 0,
        condition: {
          type: "cellValue",
          operator: "greaterThan",
          value: 5,
        },
        format: { bgColor: "#fce8e6" },
      },
    ]);
  });
});
