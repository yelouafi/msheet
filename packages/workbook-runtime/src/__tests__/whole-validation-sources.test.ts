import {afterEach, expect, it} from "vitest";
import type {DataValidationListSource, CellRange} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookDocument} from "../index";

const id = "sheet-1", runtimes: WorkbookRuntime[] = [];
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const column = area(0, 2, 1048575), row5 = area(4, 0, 4, 16383);
afterEach(() => {for (const rt of runtimes.splice(0)) rt.dispose();});
async function commit(rt: WorkbookRuntime, command: WorkbookCommand) {
  const result = await rt.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result)); return result.commit.history;
}
async function fixture(range = column, source?: DataValidationListSource) {
  const rt = createWorkbookRuntime({rows: 100, cols: 26, calculationLimits: {maxMaterializedCells: 50_000}}, () => {});
  runtimes.push(rt);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [
    {row: 1, col: 2, input: "x"}, {row: 49, col: 2, input: "y"}, {row: 3, col: 2, input: "X"},
  ]});
  await commit(rt, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(0, 0, 4)],
    condition: {kind: "list", source: source ?? direct(range), formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
  return rt;
}
function source(rt: WorkbookRuntime, sheetId = id) {
  const rules = rt.snapshot().sheet(sheetId).dataValidationRules;
  expect(rules).toHaveLength(1);
  const condition = rules![0].condition;
  if (condition.kind !== "list") throw Error("Expected list");
  return condition.source;
}
async function history(rt: WorkbookRuntime, command: WorkbookCommand, expected: DataValidationListSource, list?: string[]) {
  const before = rt.snapshot().document();
  const change = await commit(rt, command);
  expect(source(rt)).toEqual(expected);
  if (list) expect(rt.snapshot().dataValidation(id, rt.snapshot().sheet(id).dataValidationRules![0].ranges[0].start)?.list).toEqual({values: list});
  const after = rt.snapshot().document();
  expect((await rt.restore(change, "undo")).status).toBe("committed"); expect(rt.snapshot().document()).toEqual(before);
  expect((await rt.restore(change, "redo")).status).toBe("committed"); expect(rt.snapshot().document()).toEqual(after);
}
const references = new Map([
  [column, "=$C:$C"], [row5, "=$5:$5"], [area(199, 2, 299), "=$C$200:$C$300"],
  [area(0, 3, 1048575), "=$D:$D"], [area(4, 2, 1048575), "=$C$5:$C$1048576"],
  [area(5, 2, 1048575), "=$C$6:$C$1048576"], [area(149, 2, 159), "=$C$150:$C$160"],
  [area(150, 2, 160), "=$C$151:$C$161"], [area(1048575, 2), "=$C$1048576:$C$1048576"],
  [area(1048574, 2), "=$C$1048575:$C$1048575"], [area(5, 0, 5, 16383), "=$6:$6"],
  [area(8, 0, 8, 16383), "=$9:$9"], [area(0, 2, 99), "=$C$1:$C$100"],
  [area(0, 2, 100), "=$C$1:$C$101"], [area(0, 4, 1048575), "=$E:$E"], [area(0, 2, 19), "=$C$1:$C$20"],
].map(([range, formula]) => [JSON.stringify(range), formula as string]));
const direct = (range: CellRange): DataValidationListSource => {
  const formula = references.get(JSON.stringify(range));
  if (!formula) throw Error("Missing fixture reference");
  return {kind: "reference", formula};
};

it("R1 clips whole list reads and membership to 100 rows within 50000 cells", async () => {
  const rt = await fixture();
  expect(rt.snapshot().dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: ["x", "y"]});
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "y"}]});
  const before = rt.snapshot();
  expect(await rt.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "z"}]}))
    .toMatchObject({status: "rejected", code: "dataValidation", validation: [{allowedValues: ["x", "y"]}]});
  expect(rt.snapshot()).toBe(before);
  expect(rt.snapshot().cell(id, {row: 0, col: 0})?.value).toBe("y");
});

it("R2 accepts persisted whole sources, rejects invalid worksheet coordinates, and leaves beyond-grid sources empty", async () => {
  const rt = await fixture(area(199, 2, 299));
  expect(rt.snapshot().dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: [], error: "empty"});
  const before = rt.snapshot();
  expect(await rt.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "z"}]}))
    .toMatchObject({status: "rejected", code: "dataValidation", validation: [{sourceError: "empty"}]});
  expect(rt.snapshot()).toBe(before);
  const whole = await fixture(), document = whole.snapshot().document();
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime);
  expect(loaded.runtime.snapshot().document()).toEqual(document);
  expect(source(loaded.runtime)).toEqual(direct(column));
  for (const formula of ["=$C$1048577", "=$XFE$1", "=$C$0", "=$C$1.5"]) {
    const invalid: WorkbookDocument = JSON.parse(JSON.stringify(document)), condition = invalid.sheets[id].dataValidationRules![0].condition;
    if (condition.kind !== "list" || condition.source.kind !== "reference") throw Error("Expected range");
    condition.source.formula = formula;
    expect(loadWorkbookRuntime(invalid, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});

it("R2 cross-sheet clipping uses the source sheet's 20 rows", async () => {
  const rt = await fixture();
  await commit(rt, {kind: "sheet.create", name: "Lists"});
  await commit(rt, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 1, col: 2, input: "remote"}]});
  // Use a generated native document with a smaller source grid.
  const document: WorkbookDocument = JSON.parse(JSON.stringify(rt.snapshot().document()));
  document.sheets["sheet-2"].gridRows = 20;
  const condition = document.sheets[id].dataValidationRules![0].condition;
  if (condition.kind !== "list" || condition.source.kind !== "reference") throw Error("Expected range");
  condition.source.formula = "=Lists!$C:$C";
  const loaded = loadWorkbookRuntime(document, {calculationLimits: {maxMaterializedCells: 50}}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime);
  expect(loaded.runtime.snapshot().sheet("sheet-2").rows).toBe(20);
  expect(loaded.runtime.snapshot().dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: ["remote"]});
  await commit(loaded.runtime, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "remote"}]});
});

it.each(["stored", "formula"])("R3 resolves %s whole-column names without materializing the worksheet", async kind => {
  const rt = await fixture(column, {kind: "namedRange", name: "Choices"});
  if (kind === "formula") await commit(rt, {kind: "name.setFormula", sheetId: id, name: "ColumnChoices", baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!$C:$C"});
  await commit(rt, {kind: "name.setFormula", sheetId: id, name: "Choices", baseCell: {row: 0, col: 0},
    refersTo: kind === "stored" ? "=Sheet1!$C:$C" : "=ColumnChoices"});
  const loaded = loadWorkbookRuntime(rt.snapshot().document(), {calculationLimits: {maxMaterializedCells: 50_000}}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime);
  expect(loaded.runtime.snapshot().dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: ["x", "y"]});
  await commit(loaded.runtime, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "y"}, {row: 4, col: 0, input: "x"}]});
  const before = loaded.runtime.snapshot();
  expect(await loaded.runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "z"}]}))
    .toMatchObject({status: "rejected", code: "dataValidation", validation: [{allowedValues: ["x", "y"]}]});
  expect(loaded.runtime.snapshot()).toBe(before);
});

it.each([
  ["insert rows", column, "row", "insert", 0, 5, direct(column), ["x", "y"]],
  ["insert column", column, "column", "insert", 2, 1, direct(area(0, 3, 1048575)), ["x", "y"]],
  ["delete column", column, "column", "delete", 2, 1, {kind: "reference", formula: "=#REF!"}, undefined],
  ["delete rows", column, "row", "delete", 0, 3, direct(column), ["X", "y"]],
  ["edge tail", area(4, 2, 1048575), "row", "insert", 0, 1, direct(area(5, 2, 1048575)), ["y"]],
  ["past-grid finite", area(149, 2, 159), "row", "insert", 0, 1, direct(area(150, 2, 160)), undefined],
  ["last-row point", area(1048575, 2), "row", "delete", 0, 1, direct(area(1048574, 2)), undefined],
  ["row source insert columns", row5, "column", "insert", 0, 5, direct(row5), undefined],
  ["row source delete columns", row5, "column", "delete", 5, 3, direct(row5), undefined],
  ["row source insert row", row5, "row", "insert", 4, 1, direct(area(5, 0, 5, 16383)), undefined],
  ["row source delete row", row5, "row", "delete", 4, 1, {kind: "reference", formula: "=#REF!"}, undefined],
] as const)("R4 %s projects references and restores exact history", async (_label, range, axis, operation, index, count, expected, list) => {
  const rt = await fixture(range);
  await history(rt, {kind: "sheet.spliceAxis", sheetId: id, axis, operation, index, count}, expected, list ? [...list] : undefined);
});

it.each([
  ["insert down", "row", "insert", area(4, 2)],
  ["insert right", "column", "insert", area(4, 0)],
  ["delete up", "row", "delete", area(4, 2)],
] as const)("R5a %s keeps whole sources", async (_label, axis, operation, range) => {
  const rt = await fixture();
  await history(rt, {kind: "range.shiftCells", sheetId: id, axis, operation, range}, direct(column), ["x", "y"]);
});

it.each([
  ["insert down at C5", "row", "insert", area(4, 2)],
  ["insert right at A5", "column", "insert", area(4, 0)],
  ["delete up at C5", "row", "delete", area(4, 2)],
] as const)("R5a row source %s keeps 5:5 with exact history", async (_label, axis, operation, range) => {
  const rt = await fixture(row5);
  await history(rt, {kind: "range.shiftCells", sheetId: id, axis, operation, range}, direct(row5));
  expect(rt.snapshot().dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: [], error: "empty"});
});

it.each([[area(149, 2, 159), area(150, 2, 160)], [area(0, 2, 99), area(0, 2, 100)]] as const)(
  "R5b shifts finite worksheet source %j to %j", async (range, expected) => {
    const rt = await fixture(range);
    await history(rt, {kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(4, 2)}, direct(expected));
  });

it.each([
  ["C5 to E5", area(4, 2), {row: 4, col: 4}, column],
  ["C1:C5 to E1", area(0, 2, 4), {row: 0, col: 4}, column],
  ["E5 to C9", area(4, 4), {row: 8, col: 2}, column],
  ["whole C to E", column, {row: 0, col: 4}, area(0, 4, 1048575)],
] as const)("R5c cut %s commits and projects only fully contained whole sources", async (_label, sourceRange, targetStart, expected) => {
  const rt = await fixture();
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{...sourceRange.start, input: "cut"}]});
  await history(rt, {kind: "range.move", sourceSheetId: id, sourceRange, targetSheetId: id, targetStart}, direct(expected));
});

it.each([
  ["whole E onto C", column, area(0, 4, 1048575), {row: 0, col: 2}, {kind: "reference", formula: "=#REF!"}, {values: [], error: "deletedRange"}],
  ["partial E1:E5 onto C1", column, area(0, 4, 4), {row: 0, col: 2}, direct(column), {values: ["cut", "y"]}],
  ["whole row 5 to row 9", row5, row5, {row: 8, col: 0}, direct(area(8, 0, 8, 16383)), {values: ["cut"]}],
  ["whole row 9 onto row 5", row5, area(8, 0, 8, 16383), {row: 4, col: 0}, {kind: "reference", formula: "=#REF!"}, {values: [], error: "deletedRange"}],
] as const)("R5c cut %s preserves Excel source semantics and exact history", async (_label, range, sourceRange, targetStart, expected, list) => {
  const rt = await fixture(range);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: sourceRange.start.row,
    col: sourceRange.end.col === 16383 ? 2 : sourceRange.start.col, input: "cut"}]});
  await history(rt, {kind: "range.move", sourceSheetId: id, sourceRange, targetSheetId: id, targetStart}, expected);
  expect(rt.snapshot().dataValidation(id, {row: 0, col: 0})?.list).toEqual(list);
});

it("R5c finite partial cut still rejects without publishing", async () => {
  const rt = await fixture(area(0, 2, 19)), before = rt.snapshot();
  expect(await rt.execute({kind: "range.move", sourceSheetId: id, sourceRange: area(4, 2), targetSheetId: id, targetStart: {row: 4, col: 4}}))
    .toMatchObject({status: "rejected", message: "Cannot safely update a formula range that partially intersects this move or has unproven geometry. Partial references support only non-overlapping same-sheet edge strips whose destination stays inside the remaining reference; other partial, overlapping or unproven ranges are unsupported."});
  expect(rt.snapshot()).toBe(before);
});

it("R5c insert-paste retains the captured whole source", async () => {
  const rt = await fixture(), capture = rt.snapshot().captureRange(id, area(0, 0));
  await commit(rt, {kind: "range.paste", source: capture, targetSheetId: id, targetStart: {row: 4, col: 2},
    targetPlacement: {kind: "insertCells", shift: "down"}});
  const rules = rt.snapshot().sheet(id).dataValidationRules;
  expect(rules).toHaveLength(2);
  expect(rules!.map(rule => rule.condition)).toEqual([{kind: "list", source: direct(column), formulaAnchor: {row: 0, col: 0}}, {kind: "list", source: direct(column), formulaAnchor: {row: 4, col: 2}}]);
});

it("R6 sheet copy retains whole extent and rebinds its source sheet", async () => {
  const rt = await fixture();
  await commit(rt, {kind: "sheet.duplicate", sheetId: id, beforeSheetId: null});
  expect(source(rt, "sheet-2")).toEqual({kind: "reference", formula: "=$C:$C"});
  expect(rt.snapshot().dataValidation("sheet-2", {row: 0, col: 0})?.list).toEqual({values: ["x", "y"]});
});


it("R1 memoizes resolved areas within a bulk validation pass", async () => {
  const seed = await fixture();
  const document: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document()));
  document.sheets[id].gridRows = 1000;
  document.sheets[id].dataValidationRules![0].ranges = [area(0, 0, 99)];
  const loaded = loadWorkbookRuntime(document, {calculationLimits: {maxMaterializedCells: 50_000}}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime);
  await commit(loaded.runtime, {kind: "cells.write", sheetId: id, writes: Array.from({length: 100}, (_, row) => ({row, col: 0, input: "y"}))});
  const values = Array.from({length: 100}, (_, row) => loaded.runtime.snapshot().cell(id, {row, col: 0})?.value);
  expect(values).toHaveLength(100);
  expect(new Set(values)).toEqual(new Set(["y"]));
});

it("R1 memo isolates distinct whole-source rules in one candidate", async () => {
  const rt = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  runtimes.push(rt);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 1, col: 2, input: "x"}, {row: 1, col: 3, input: "y"}]});
  for (const [row, col] of [[0, 2], [1, 3]]) await commit(rt, {kind: "dataValidation.create", sheetId: id, definition: {
    ranges: [area(row, 0)], condition: {kind: "list", source: direct(area(0, col, 1048575)), formulaAnchor: {row, col: 0}}, allowBlank: true, invalidBehavior: "reject",
  }});
  expect(rt.snapshot().sheet(id).dataValidationRules).toHaveLength(2);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "x"}, {row: 1, col: 0, input: "y"}]});
  expect([rt.snapshot().cell(id, {row: 0, col: 0})?.value, rt.snapshot().cell(id, {row: 1, col: 0})?.value]).toEqual(["x", "y"]);
  const before = rt.snapshot();
  const result = await rt.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "y"}]});
  expect(result).toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 0, col: 0, allowedValues: ["x"]}]});
  if (result.status !== "rejected") throw Error("Expected rejection");
  expect(result.validation).toHaveLength(1);
  expect(rt.snapshot()).toBe(before);
});

it("R1 memo excludes relative whole-column names at each written coordinate", async () => {
  const rt = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  runtimes.push(rt);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 1, col: 2, input: "x"}, {row: 1, col: 3, input: "y"}]});
  await commit(rt, {kind: "name.setFormula", sheetId: id, name: "Choices", baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!C:C"});
  await commit(rt, {kind: "dataValidation.create", sheetId: id, definition: {
    ranges: [area(0, 0, 0, 1)], condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}, allowBlank: true, invalidBehavior: "reject",
  }});
  expect(rt.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "x"}, {row: 0, col: 1, input: "y"}]});
  expect([rt.snapshot().cell(id, {row: 0, col: 0})?.value, rt.snapshot().cell(id, {row: 0, col: 1})?.value]).toEqual(["x", "y"]);
  const before = rt.snapshot();
  const result = await rt.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "y"}, {row: 0, col: 1, input: "y"}]});
  expect(result).toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 0, col: 0, allowedValues: ["x"]}]});
  if (result.status !== "rejected") throw Error("Expected rejection");
  expect(result.validation).toHaveLength(1);
  expect(rt.snapshot()).toBe(before);
});

it("R1 memo reads source writes from the settled candidate", async () => {
  const rt = await fixture();
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [
    {row: 59, col: 2, input: "z"}, {row: 0, col: 0, input: "z"}, {row: 1, col: 0, input: "z"},
  ]});
  expect([rt.snapshot().cell(id, {row: 59, col: 2})?.value, rt.snapshot().cell(id, {row: 0, col: 0})?.value,
    rt.snapshot().cell(id, {row: 1, col: 0})?.value]).toEqual(["z", "z", "z"]);
  expect(source(rt)).toEqual(direct(column));
  expect(rt.snapshot().dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: ["x", "y", "z"]});
});
