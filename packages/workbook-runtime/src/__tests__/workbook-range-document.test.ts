import {expect, it} from "vitest";
import {createWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument, importWorkbookRangeDocuments} from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 0, col: 1}};
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=B1+1"}, {row: 0, col: 1, input: "4"}]});
  return {runtime, document: exportWorkbookRangeDocument(runtime.snapshot().captureRange(sheetId, range))};
}
it("accepts omitted optional range rules while rejecting explicit malformed rule collections", async () => {
  const {document} = await fixture();
  const {conditionalFormats: _formats, dataValidationRules: _validation, ...sheet} = document.sheet;
  const source = importWorkbookRangeDocument({...document, sheet});
  expect(exportWorkbookRangeDocument(source).sheet).toMatchObject({conditionalFormats: [], dataValidationRules: []});
  for (const field of ["conditionalFormats", "dataValidationRules"])
    expect(() => importWorkbookRangeDocument({...document, sheet: {...sheet, [field]: null}})).toThrow();
});
it("exports equivalent rule formulas at the first covered cell for single-expression consumers", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const coverage = {start: {row: 1, col: 1}, end: {row: 3, col: 2}}, selected = {start: {row: 2, col: 1}, end: {row: 2, col: 2}};
  const setup = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "3"}, {row: 2, col: 2, input: "4"}]},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [coverage], condition: {type: "formula", formula: "=B2>0"}, format: {bold: true}}},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: coverage.start, end: {row: 3, col: 1}}],
      condition: {kind: "customFormula", formula: "=B2>0", formulaAnchor: coverage.start}, allowBlank: true, invalidBehavior: "reject"}},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 2}, end: coverage.end}],
      condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: "=B2+$A$1"},
        formulaAnchor: {row: 1, col: 2}}, allowBlank: true, invalidBehavior: "reject"}},
  ]});
  expect(setup, JSON.stringify(setup)).toMatchObject({status: "committed"});
  const before = runtime.snapshot(), capture = before.captureRange(sheetId, selected), original = exportWorkbookRangeDocument(capture);
  const projected = exportWorkbookRangeDocument(capture, {}, {ruleFormulaAnchors: "first-covered-cell"});
  expect(original.sheet.conditionalFormats![0].condition).toEqual({type: "formula", formula: "=B2>0"});
  expect(projected.sheet.conditionalFormats![0]).toMatchObject({formulaAnchor: selected.start, condition: {formula: "=B3>0"}});
  expect(projected.sheet.dataValidationRules).toMatchObject([
    {condition: {kind: "customFormula", formula: "=B3>0", formulaAnchor: selected.start}},
    {condition: {kind: "number", operand: {formula: "=B3+$A$1"}, formulaAnchor: selected.end}},
  ]);
  const target = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await target.execute({kind: "range.paste", source: importWorkbookRangeDocument(projected), targetSheetId: sheetId,
    targetStart: {row: 5, col: 3}})).status).toBe("committed");
  expect(target.snapshot().format(sheetId, {row: 5, col: 3}).format?.bold).toBe(true);
  for (const [col, input] of [[3, "-1"], [4, "2"]] as const)
    expect((await target.execute({kind: "cells.write", sheetId, writes: [{row: 5, col, input}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before); expect(exportWorkbookRangeDocument(capture)).toEqual(original);
  expect(() => exportWorkbookRangeDocument(capture, {maxExpressionSteps: 1}, {ruleFormulaAnchors: "first-covered-cell"})).toThrow(/limit/);
  let invoked = false;
  const options = Object.defineProperty({}, "ruleFormulaAnchors", {get() {invoked = true; return "first-covered-cell";}});
  expect(() => exportWorkbookRangeDocument(capture, {}, options)).toThrow(); expect(invoked).toBe(false);
  await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 2, count: 1});
  const historical = runtime.snapshot().captureRange(sheetId, {...selected, end: {row: 3, col: 2}});
  // Uniform structural histories now collapse and can be represented by one expression.
  const canonical = exportWorkbookRangeDocument(historical, {}, {ruleFormulaAnchors: "first-covered-cell"});
  expect(canonical.sheet.conditionalFormats).toHaveLength(1);
  expect(canonical.sheet.conditionalFormats![0]).toMatchObject({formulaAnchor: {row: 2, col: 1}, condition: {formula: "=B3>0"}});
  expect(canonical.sheet.dataValidationRules).toHaveLength(2);
  expect(canonical.sheet.dataValidationRules).toMatchObject([
    {condition: {kind: "customFormula", formula: "=B3>0", formulaAnchor: {row: 2, col: 1}}},
    {condition: {kind: "number", operand: {formula: "=B3+$A$1"}, formulaAnchor: {row: 2, col: 2}}},
  ]);
  // A nonuniform program still cannot be flattened for single-expression consumers.
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [coverage], condition: {type: "formula", formula: "=B3>0"}, format: {italic: true},
  }})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1})).status).toBe("committed");
  const nonuniform = runtime.snapshot().captureRange(sheetId, coverage);
  expect(() => exportWorkbookRangeDocument(nonuniform, {}, {ruleFormulaAnchors: "first-covered-cell"})).toThrow(/retained formula program/);
});
it("round-trips detached cells across runtimes without source or input mutation authority", async () => {
  const {runtime, document} = await fixture();
  expect(Object.isFrozen(document.sheet.cells)).toBe(true);
  const decoded = JSON.parse(JSON.stringify(document)), source = importWorkbookRangeDocument(decoded);
  decoded.sheet.cells[1].data.content.value.value = 100;
  const target = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const before = target.snapshot();
  const result = await target.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: 2, col: 2}});
  expect(result.status).toBe("committed");
  expect(target.snapshot().cell(sheetId, {row: 2, col: 2})?.input).toBe("=D3+1");
  expect(target.snapshot().cell(sheetId, {row: 2, col: 3})?.value).toEqual({kind: "number", value: 4});
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 4});
  if (result.status !== "committed") throw new Error("Expected paste");
  await target.restore(result.commit.history, "undo"); expect(target.snapshot().document()).toEqual(before.document());
});
it("rejects outside cells, malformed content, unknown fields and accessors before making a token", async () => {
  const {document} = await fixture();
  for (const mutate of [
    (value: any) => {value.sheet.cells[0].row = 2;},
    (value: any) => {value.sheet.cells[1].data.content.value = {kind: "number", value: Infinity};},
    (value: any) => {value.sheet.protection = {};},
    (value: any) => {value.values = [{row: 2, col: 0, data: {kind: "number", value: 1}}];},
    (value: any) => {value.sheet.columnWidths = {2: 120};},
    (value: any) => {value.sheet.borderEdges = {"v:1:2": {start: {order: 1, style: {color: "#ff0000", width: 1, lineStyle: "solid"}}}};},
    (value: any) => {value.sheet.dataValidationRules = [{id: "outside", ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}],
      condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}];},
    (value: any) => {value.range.start.col = 2;},
    (value: any) => {value.sheet.cells.push(value.sheet.cells[0]);},
  ]) {
    const value = JSON.parse(JSON.stringify(document)); mutate(value);
    expect(() => importWorkbookRangeDocument(value)).toThrow();
  }
  let invoked = false;
  const value = {...document}; Object.defineProperty(value, "sheet", {get() {invoked = true; return document.sheet;}});
  expect(() => importWorkbookRangeDocument(value)).toThrow(); expect(invoked).toBe(false);
  expect(() => importWorkbookRangeDocument(document, {maxMaterializedCells: 1})).toThrow(/limit/);
});
it("rehosts copied rules when independent workbooks reuse a sheet ID with different names", async () => {
  const {runtime} = await fixture();
  await runtime.execute({kind: "sheet.rename", sheetId, name: "Origin"});
  await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range],
    condition: {type: "formula", formula: "=A1>0"}, format: {bold: true}}});
  const source = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(runtime.snapshot().captureRange(sheetId, range)))));
  const target = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await target.execute({kind: "sheet.rename", sheetId, name: "Destination"});
  expect((await target.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: 2, col: 2}})).status).toBe("committed");
  const rule = target.snapshot().document().sheets[sheetId].conditionalFormats![0];
  expect(rule.formulaBindings?.[0].bindings[0].basis.host).toEqual({id: sheetId, name: "Destination"});
  const copied = target.snapshot().captureRange(sheetId, {start: {row: 2, col: 2}, end: {row: 2, col: 3}});
  expect(() => importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(copied))))).not.toThrow();
});

it("shares a single import budget across regions and rejects array accessors", async () => {
  const {document} = await fixture();
  expect(importWorkbookRangeDocuments([document, document])).toHaveLength(2);
  expect(() => importWorkbookRangeDocuments([document, document], {maxMaterializedCells: 7})).toThrow(/limit/);
  let invoked = false;
  const documents = [document]; Object.defineProperty(documents, "0", {get() {invoked = true; return document;}});
  expect(() => importWorkbookRangeDocuments(documents)).toThrow(); expect(invoked).toBe(false);
});

it.each(["column", "row"] as const)("round trips whole-%s CF and DV coverage through JSON and pastes exact worksheet coverage", async axis => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  const whole = axis === "column" ? {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}
    : {start: {row: 4, col: 0}, end: {row: 4, col: 16383}};
  const targetStart = axis === "column" ? {row: 0, col: 4} : {row: 6, col: 0};
  const pasted = axis === "column" ? {start: {row: 0, col: 4}, end: {row: 1048575, col: 4}}
    : {start: {row: 6, col: 0}, end: {row: 6, col: 16383}};
  try {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [whole],
      condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bold: true}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [whole],
      condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "warn"}})).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(runtime.snapshot().captureRange(sheetId, whole))));
    expect(document.axis).toBe(axis === "column" ? "columns" : "rows");
    expect(document.sheet.conditionalFormats.map((rule: {ranges: unknown}) => rule.ranges)).toEqual([[whole]]);
    expect(document.sheet.dataValidationRules.map((rule: {ranges: unknown}) => rule.ranges)).toEqual([[whole]]);
    const source = importWorkbookRangeDocument(document);
    expect((await runtime.execute({kind: "range.paste", source, targetSheetId: sheetId, targetStart})).status).toBe("committed");
    const sheet = runtime.snapshot().document().sheets[sheetId];
    expect(sheet.conditionalFormats?.map(rule => rule.ranges)).toEqual([[whole], [pasted]]);
    expect(sheet.dataValidationRules?.map(rule => rule.ranges)).toEqual([[whole], [pasted]]);
    const outside = JSON.parse(JSON.stringify(document));
    outside.sheet.conditionalFormats[0].ranges[0].end[axis === "column" ? "col" : "row"]++;
    expect(() => importWorkbookRangeDocument(outside)).toThrow("Range document contains outside rule coverage.");
    // Strip both whole-axis fields so this fixture still reaches the finite rule-coverage guard.
    const finite = {...document, axis: undefined, axisOutlines: undefined};
    expect(() => importWorkbookRangeDocument(finite)).toThrow("Range document contains outside rule coverage.");
  } finally {runtime.dispose();}
});
