import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
const range = (row: number, col: number, endRow = row) => ({start: {row, col}, end: {row: endRow, col}});
const options = {mode: "values" as const, operation: "none" as const, transpose: false, skipBlanks: false};

it.each([
  {mode: "decimal" as const, formula: "=1/2", value: 0.5, input: "0.5"},
  {mode: "wholeNumber" as const, formula: "=1", value: 1, input: "1"},
])("validates formula and spill-child Values as typed $mode numbers with exact history", async ({mode, formula, value, input}) => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "fr-FR", decimalSeparator: ","}, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: formula}, {row: 1, col: 0, input: `=SEQUENCE(2;1;${value === 0.5 ? "0,5" : "1"};0)`},
      {row: 4, col: 0, input: "=2"}, {row: 5, col: 0, input: '=TRUE'},
      {row: 10, col: 0, input: "=SEQUENCE(2;1;2;0)"}, {row: 12, col: 0, input: "=SEQUENCE(2;1;0,5;0)"},
      {row: 7, col: 0, input: '=1/0'}, {row: 8, col: 0, input: '="0,5"'}, {row: 9, col: 0, input: '=1/2'},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(0, 2, 1)], allowBlank: false, invalidBehavior: "reject", condition: {kind: "number", mode, operator: "between",
        operand: {kind: "literal", value: 0}, operand2: {kind: "literal", value: 1}},
    }})).status).toBe("committed");
    // Typing the same value is the control, independent of captured input spelling.
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: value === 0.5 ? "0,5" : "1"}]})).status).toBe("committed");
    for (const sourceRow of [0, 2]) {
      const before = runtime.snapshot();
      const result = await runtime.execute({kind: "range.pasteSpecial", sources: [before.captureRange(sheetId, range(sourceRow, 0))], targetSheetId: sheetId, targetRange: range(0, 2, 1), options});
      expect(result.status).toBe("committed");
      const after = runtime.snapshot();
      const contents = after.document().sheets[sheetId].cells.filter(cell => cell.col === 2).map(cell => cell.data.content);
      expect(contents).toEqual([
        {kind: "literal", input, value: {kind: "number", value}},
        {kind: "literal", input, value: {kind: "number", value}},
      ]);
      expect(after.cell(sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value});
      if (result.status !== "committed") throw Error("Expected Values commit");
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
      // Return to the typed control so each capture independently produces a commit.
      await runtime.restore(result.commit.history, "undo");
    }
    for (const sourceRow of mode === "wholeNumber" ? [4, 5, 7, 8, 9, 11, 13] : [4, 5, 7, 8, 11]) {
      const before = runtime.snapshot();
      const result = await runtime.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [{row: 15, col: 0, input: "must not publish"}]},
        {kind: "range.pasteSpecial", sources: [before.captureRange(sheetId, range(sourceRow, 0))], targetSheetId: sheetId, targetRange: range(0, 2, 1), options},
      ]});
      expect(result).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(result.validation).toHaveLength(2);
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().cell(sheetId, {row: 15, col: 0})).toBeUndefined();
    }
  } finally {runtime.dispose();}
});

it("packed filtered copy commits source-less numeric values into decimal validation", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "fr-FR", decimalSeparator: ","}}, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "keep"}, {row: 0, col: 1, input: "value"},
      {row: 1, col: 0, input: "x"}, {row: 1, col: 1, input: "=1/2"},
      {row: 2, col: 0, input: "y"}, {row: 2, col: 1, input: "=2"},
      {row: 3, col: 0, input: "x"}, {row: 3, col: 1, input: "=1/2"},
    ]});
    await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, criteria: {0: {type: "equals", value: "x"}}});
    await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(4, 2, 5)], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 0}, operand2: {kind: "literal", value: 1}}}});
    const before = runtime.snapshot(), source = before.captureRange(sheetId, range(1, 1, 3), {visibleCellsInFilterMode: true});
    expect(source.rows).toBe(2);
    expect(source.visibleSource?.rows).toEqual([{start: 1, end: 1}, {start: 3, end: 3}]);
    const result = await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(4, 2, 5), options});
    expect(result.status).toBe("committed");
    const after = runtime.snapshot();
    expect(after.document().sheets[sheetId].cells.filter(cell => cell.col === 2).map(cell => cell.data.content)).toEqual([
      {kind: "literal", input: "0.5", value: {kind: "number", value: 0.5}},
      {kind: "literal", input: "0.5", value: {kind: "number", value: 0.5}},
    ]);
    expect(after.cellEditorInput(sheetId, {row: 4, col: 2})).toBe("0,5");
    expect(after.sheet(sheetId).dataValidationRules).toHaveLength(1);
    if (result.status !== "committed") throw Error("Expected packed commit");
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 1, input: "=2"}]});
    const invalidBefore = runtime.snapshot(), invalidSource = invalidBefore.captureRange(sheetId, range(1, 1, 3), {visibleCellsInFilterMode: true});
    const rejected = await runtime.execute({kind: "range.pasteSpecial", sources: [invalidSource], targetSheetId: sheetId, targetRange: range(4, 2, 5), options});
    expect(rejected).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(rejected.validation).toHaveLength(1);
    expect(runtime.snapshot()).toBe(invalidBefore);
  } finally {runtime.dispose();}
});

it.each([
  {formula: "=1/2", text: "0,5", value: {kind: "number", value: 0.5}},
  {formula: "=TRUE", text: "VRAI", value: true},
])("French list validation treats captured $formula like the same typed value", async ({formula, text, value}) => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","}}, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: formula}]});
    await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 2)], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "literal", values: [text]}}}});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: text}]})).status).toBe("committed");
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: "range.pasteSpecial", sources: [before.captureRange(sheetId, range(0, 0))], targetSheetId: sheetId, targetRange: range(0, 2), options});
    expect(result.status).toBe("committed");
    const after = runtime.snapshot();
    expect(after.cell(sheetId, {row: 0, col: 2})?.value).toEqual(value);
    expect(after.cell(sheetId, {row: 0, col: 2})).not.toHaveProperty("source");
    if (result.status !== "committed") throw Error("Expected localized list commit");
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
