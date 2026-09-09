import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

it("preserves original German numeric validation input and blank semantics", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {}), sheetId = "sheet-1";
  const write = (row: number, input: string) => runtime.execute({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});
  try {
    expect((await runtime.execute({kind: "workbook.setSettings", settings: {locale: "de-DE", decimalSeparator: ",", thousandsSeparator: "."}})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 4, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "between",
        operand: {kind: "literal", value: 1000.5}, operand2: {kind: "literal", value: 2000.5}},
    }})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0]?.id).toBe("rule-1");
    expect((await write(0, "1.234,5")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("1234,5");
    for (const [index, input] of ["", "not a number", "01/01/2026", "TRUE"].entries()) {
      const before = runtime.snapshot();
      expect(await write(index + 1, input)).toMatchObject({status: "rejected", code: "dataValidation", validation: [{constraint: "decimal"}]});
      expect(runtime.snapshot()).toBe(before);
    }
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "number", mode: "wholeNumber", operator: "greaterThanOrEqual", operand: {kind: "literal", value: 1}},
    }})).status).toBe("committed");
    expect((await write(5, "2")).status).toBe("committed");
    expect(await write(5, "2,5")).toMatchObject({status: "rejected", code: "dataValidation", validation: [{constraint: "wholeNumber"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.input).toBe("2");
  } finally {runtime.dispose();}
});
