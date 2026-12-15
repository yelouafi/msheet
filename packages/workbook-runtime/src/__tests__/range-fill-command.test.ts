import {expect, it, vi} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {readStoredCell} from "../internal/cell-store";
const id = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 3, col: 0}};
const fill = {kind: "range.fill" as const, sheetId: id, range, options: {kind: "copy" as const, direction: "down" as const}};
const write = (writes: {row: number; col: number; input: string}[]) => ({kind: "cells.write" as const, sheetId: id, writes});
const cell = (runtime: WorkbookRuntime, row: number, col = 0) => readStoredCell(runtime.read().state.document.sheets[id].cells, row, col);
it("commits cells, formulas, borders and range rules once and restores them together", async () => {
  const notify = vi.fn(), runtime = new WorkbookRuntime({rows: 20, cols: 20}, notify);
  await runtime.execute(write([{row: 0, col: 0, input: "=B1+1"}, {row: 2, col: 1, input: "5"}]));
  await runtime.execute({kind: "cells.borders", sheetId: id, writes: [{row: 0, col: 0, side: "right", style: {color: "#ff0000"}}]});
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: range.start, end: range.start}],
    allowBlank: false, invalidBehavior: "reject", condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "literal", value: 0}}}});
  const before = runtime.read().state; const unsubscribe = runtime.subscribe(notify);
  const result = await runtime.execute(fill);
  unsubscribe(); expect(result.status).toBe("committed"); expect(notify).toHaveBeenCalledTimes(1);
  expect(cell(runtime, 2)).toMatchObject({value: {content: {kind: "formula", formula: "=B3+1"}}});
  expect(readStoredCell(runtime.read().state.calculation.cells[id], 2, 0)).toMatchObject({value: {value: {kind: "number", value: 6}}});
  const after = runtime.read().state;
  expect(after.document.sheets[id].dataValidationRules?.map(rule => rule.id)).toEqual(["rule-1", "rule-2"]);
  expect(after.document.sheets[id].borderEdges["v:1:3"]).toBeDefined();
  if (result.status !== "committed") throw Error("Expected commit");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});
it("uses settled formula seeds for series and leaves values beyond the stop untouched", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute(write([{row: 0, col: 0, input: "=1+1"}, {row: 3, col: 0, input: "keep"}]));
  expect((await runtime.execute({...fill, options: {kind: "series", direction: "down", seriesType: "number", step: 1, stopValue: 4}})).status).toBe("committed");
  expect(cell(runtime, 2)).toMatchObject({value: {content: {kind: "literal", value: {kind: "number", value: 4}}}});
  expect(cell(runtime, 3)).toMatchObject({value: {content: {input: "keep"}}});
});
it("captures a spill-child seed without changing authored source cells", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute(write([{row: 0, col: 0, input: "=SEQUENCE(2)"}]));
  const result = await runtime.execute({...fill, range: {start: {row: 1, col: 0}, end: {row: 1, col: 3}}, options: {kind: "copy", direction: "right"}});
  expect(result.status).toBe("committed");
  expect(cell(runtime, 1)).toEqual({present: false});
  expect(cell(runtime, 1, 3)).toMatchObject({value: {content: {kind: "literal", value: {kind: "number", value: 2}}}});
  expect(readStoredCell(runtime.read().state.calculation.cells[id], 1, 0)).toMatchObject({value: {spill: {kind: "child"}}});
});
it("validates prepared fill targets against rules introduced later in the batch", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute(write([{row: 0, col: 0, input: "bad"}]));
  const before = runtime.read();
  expect(await runtime.execute({kind: "workbook.batch", commands: [fill,
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}],
      allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}}]})).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(runtime.read()).toBe(before);
});
it("checks original protection and preserves no-op versions", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  const empty = runtime.read(); expect((await runtime.execute(fill)).status).toBe("unchanged"); expect(runtime.read()).toBe(empty);
  await runtime.execute(write([{row: 0, col: 0, input: "1"}]));
  await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {locked: false}}]});
  await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults, formatCells: true}}});
  const before = runtime.read();
  expect(await runtime.execute(fill)).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.read()).toBe(before);
});
it("does not validate destinations skipped by a stopped series in the final batch", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute(write([{row: 0, col: 0, input: "1"}, {row: 3, col: 0, input: "bad"}]));
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {...fill, options: {kind: "series", direction: "down", seriesType: "number", step: 1, stopValue: 3}},
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}],
      allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}},
  ]})).status).toBe("committed");
  expect(cell(runtime, 3)).toMatchObject({value: {content: {input: "bad"}}});
});
it("settles metadata-only fills and validates unchanged filled values in a later batch", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.borders", sheetId: id, writes: [{row: 0, col: 0, side: "right", style: {color: "#ff0000"}}]});
  expect((await runtime.execute(fill)).status).toBe("committed");
  expect(runtime.read().state.document.sheets[id].borderEdges["v:1:3"]).toBeDefined();
  const other = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await other.execute(write([0, 1, 2, 3].map(row => ({row, col: 0, input: String(row + 1)}))));
  const before = other.read();
  expect(await other.execute({kind: "workbook.batch", commands: [
    {...fill, options: {kind: "series", direction: "down", seriesType: "number", step: 1}},
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}],
      allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}},
  ]})).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(other.read()).toBe(before);
});
it("treats invalid series steps as bounded no-ops before capturing the source", async () => {
  const runtime = new WorkbookRuntime({rows: 1000000, cols: 20}, () => {});
  await runtime.execute(write([{row: 0, col: 0, input: "1"}]));
  const before = runtime.read();
  for (const step of [0, NaN, Infinity]) {
    expect((await runtime.execute({...fill, range: {start: range.start, end: {row: 999999, col: 0}},
      options: {kind: "series", direction: "down", seriesType: "number", step}})).status).toBe("unchanged");
    expect(runtime.read()).toBe(before);
  }
});

it.each([
  {seriesType: "number" as const, step: 0.5, second: 1, third: 1.5, total: 3},
  {seriesType: "text-number" as const, step: 1, second: 0.6, third: 0.7, total: 1.8},
])("French $seriesType series from a Values literal stays numeric and restores exact documents", async ({seriesType, step, second, third, total}) => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " "}}, error => {throw error;});
  try {
    await runtime.execute(write([{row: 0, col: 2, input: "=1/2"}, {row: 0, col: 3, input: "=SUM(A1:A3)"}]));
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [runtime.snapshot().captureRange(id, {start: {row: 0, col: 2}, end: {row: 0, col: 2}})],
      targetSheetId: id, targetRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}})).status).toBe("committed");
    const before = runtime.snapshot();
    const result = await runtime.execute({...fill, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, options: {kind: "series", direction: "down", seriesType, step}});
    expect(result.status).toBe("committed");
    const after = runtime.snapshot();
    expect(after.cells(id, {start: {row: 0, col: 0}, end: {row: 2, col: 0}}).map(entry => entry.cell.value)).toEqual([
      {kind: "number", value: 0.5}, {kind: "number", value: second}, {kind: "number", value: third},
    ]);
    expect(after.cell(id, {row: 0, col: 3})?.value).toEqual({kind: "number", value: total});
    if (result.status !== "committed") throw Error("Expected series commit");
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
