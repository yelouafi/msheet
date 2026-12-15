import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", cell = {row: 0, col: 0};
const range = {start: cell, end: cell};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  expect((await runtime.execute(command)).status).toBe("committed");
}
for (const {text, ...settings} of [{locale: "en-US", decimalSeparator: ".", thousandsSeparator: ",", text: "2.5"},
  {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " ", text: "2,5"}]) {
  it(`${settings.locale} recalculates comparisons and criteria after number becomes text`, async () => {
    const runtime = createWorkbookRuntime({settings, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    try {
      await commit(runtime, {kind: "cells.write", sheetId, writes: [
        {...cell, input: text}, {row: 0, col: 1, input: "x"},
        {row: 1, col: 0, input: '=""'}, {row: 2, col: 0, input: "TRUE"},
        {row: 0, col: 2, input: "=A1=2.5"}, {row: 1, col: 2, input: '=COUNTIF(A1,"<3")'},
        {row: 2, col: 2, input: '=SUMIF(B1,"x",A1)'}, {row: 3, col: 2, input: '=A20=0'},
        {row: 4, col: 2, input: '=A20=""'}, {row: 5, col: 2, input: '=A2=0'},
        {row: 6, col: 2, input: '=A3=1'}, {row: 7, col: 2, input: '=A20=FALSE'},
      ]});
      const values = () => Array.from({length: 8}, (_, row) => runtime.snapshot().cell(sheetId, {row, col: 2})?.value);
      expect(values()).toEqual([true, {kind: "number", value: 1}, {kind: "number", value: 2.5}, true, true, false, false, true]);
      const before = runtime.snapshot();
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{...cell, input: text, interpretation: "text"}]});
      expect(runtime.snapshot().cell(sheetId, cell)?.value).toBe(text);
      expect(values()).toEqual([false, {kind: "number", value: 0}, {kind: "number", value: 0}, true, true, false, false, true]);
      expect(before.cell(sheetId, {row: 0, col: 2})?.value).toBe(true);
    } finally {runtime.dispose();}
  });
  it(`${settings.locale} applies CF expression when numeric text is greater than a number`, async () => {
    const runtime = createWorkbookRuntime({settings}, () => {});
    try {
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{...cell, input: text, interpretation: "text"}]});
      await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range],
        condition: {type: "formula", formula: "=A1>2"}, format: {bold: true}}});
      expect(runtime.snapshot().formats(sheetId, range).map(entry => ({row: entry.row, col: entry.col, bold: entry.format?.bold})))
        .toEqual([{row: 0, col: 0, bold: true}]);
    } finally {runtime.dispose();}
  });
  it(`${settings.locale} rejects numeric text against custom DV comparison`, async () => {
    const runtime = createWorkbookRuntime({settings}, () => {});
    try {
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{...cell, input: "1"}]});
      await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range], allowBlank: false,
        invalidBehavior: "reject", condition: {kind: "customFormula", formula: "=A1<3", formulaAnchor: cell}}});
      const before = runtime.snapshot();
      const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: text, interpretation: "text"}]});
      expect(result).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(result.validation).toHaveLength(1);
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().cell(sheetId, cell)?.value).toEqual({kind: "number", value: 1});
    } finally {runtime.dispose();}
  });
}
