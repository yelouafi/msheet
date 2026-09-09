import {expect, it, vi} from "vitest";
import * as formulaLanguage from "@msheet/formula-language";
import {createWorkbookRuntime} from "../index";

it("parses each original unvalidated batch input once without a validation prepass", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  const parse = vi.spyOn(formulaLanguage, "createCellDataFromInput");
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "1"}, {row: 0, col: 1, input: "2"}, {row: 0, col: 2, input: "3"},
    ]})).status).toBe("committed");
    expect(parse).toHaveBeenCalledTimes(3);
    expect(parse.mock.calls.map(call => call[0])).toEqual(["1", "2", "3"]);
  } finally {parse.mockRestore(); runtime.dispose();}
});

it("reuses parsed inputs for the original mixed numeric-validation batch", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "number", mode: "wholeNumber", operator: "equal", operand: {kind: "literal", value: 1}},
    }})).status).toBe("committed");
    const parse = vi.spyOn(formulaLanguage, "createCellDataFromInput");
    try {
      expect((await runtime.execute({kind: "cells.write", sheetId,
        writes: Array.from({length: 10}, (_, row) => ({row, col: 0, input: String(row + 1)}))})).status).toBe("committed");
      // The old engine parsed the one numeric target twice (11 calls total).
      // Validation now reads the prepared candidate, so all ten inputs parse once.
      expect(parse).toHaveBeenCalledTimes(10);
      expect(parse.mock.calls.map(call => call[0])).toEqual(Array.from({length: 10}, (_, row) => String(row + 1)));
    } finally {parse.mockRestore();}
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "2"}]}))
      .toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
