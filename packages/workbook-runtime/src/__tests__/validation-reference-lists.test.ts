import {afterEach, expect, it} from "vitest";
import {normalizeDataValidationRule} from "@msheet/data-validation";
import {translateFormulaReferences} from "@msheet/formula-language";
import {expandRuns} from "./helpers/expand-rule-runs";
import {createWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const id = "sheet-1", runtimes: WorkbookRuntime[] = [];
const area = (row: number, col: number, last = row, right = col) => ({start: {row, col}, end: {row: last, col: right}});
afterEach(() => {for (const rt of runtimes.splice(0)) rt.dispose();});
async function commit(rt: WorkbookRuntime, command: WorkbookCommand) {
  const result = await rt.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit.history;
}
async function fixture() {
  const rt = createWorkbookRuntime({rows: 100, cols: 40}, () => {}); runtimes.push(rt);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: ["a", "b", "c", "d", "e", "f", "g", "h"].map((input, row) => ({row, col: 7, input}))});
  await commit(rt, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(0, 0, 2)],
    condition: {kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 0, col: 0}},
    allowBlank: true, invalidBehavior: "reject"}});
  return rt;
}
it("dvl resolves each cell and shares dropdown and write-validation membership", async () => {
  const rt = await fixture();
  expect([0, 1, 2].map(row => rt.snapshot().dataValidation(id, {row, col: 0})?.list)).toEqual([
    {values: ["a", "b", "c"]}, {values: ["b", "c", "d"]}, {values: ["c", "d", "e"]},
  ]);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "a"}, {row: 1, col: 0, input: "d"}, {row: 2, col: 0, input: "e"}]});
  const before = rt.snapshot();
  expect(await rt.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 0, input: "a"}]})).toMatchObject({status: "rejected", code: "dataValidation", validation: [{allowedValues: ["b", "c", "d"]}]});
  expect(rt.snapshot()).toBe(before);
  expect(rt.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
});

async function reference(rt: WorkbookRuntime, col: number, formula: string, last = 2) {
  await commit(rt, {kind: "dataValidation.apply", sheetId: id, definition: {ranges: [area(0, col, last)],
    condition: {kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col}}, allowBlank: true, invalidBehavior: "reject"}});
}
const read = (rt: WorkbookRuntime, row: number, col = 0, sheetId = id) => rt.snapshot().dataValidation(sheetId, {row, col});
it("dvl flags and copy publish rebased formulas, anchors and per-cell lists", async () => {
  const rt = await fixture();
  await reference(rt, 1, "=$H1:$H3"); await reference(rt, 2, "=H$1:H$3"); await reference(rt, 3, "=$H$1:$H$3");
  expect([1, 2, 3].map(col => read(rt, 1, col)?.list)).toEqual([{values: ["b", "c", "d"]}, {values: ["a", "b", "c"]}, {values: ["a", "b", "c"]}]);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [
    {row: 9, col: 11, input: "L10"}, {row: 10, col: 11, input: "L11"}, {row: 11, col: 11, input: "L12"},
    {row: 9, col: 7, input: "H10"}, {row: 10, col: 7, input: "H11"}, {row: 11, col: 7, input: "H12"},
    {row: 0, col: 11, input: "L1"}, {row: 1, col: 11, input: "L2"}, {row: 2, col: 11, input: "L3"},
  ]});
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 3, input: "a"}]});
  const history = await commit(rt, {kind: "range.paste", source: rt.snapshot().captureRange(id, area(0, 0, 0, 3)), targetSheetId: id, targetStart: {row: 9, col: 4}});
  expect([4, 5, 6, 7].map(col => read(rt, 9, col)?.rule.condition)).toEqual([
    {kind: "list", source: {kind: "reference", formula: "=L10:L12"}, formulaAnchor: {row: 9, col: 4}},
    {kind: "list", source: {kind: "reference", formula: "=$H10:$H12"}, formulaAnchor: {row: 9, col: 5}},
    {kind: "list", source: {kind: "reference", formula: "=L$1:L$3"}, formulaAnchor: {row: 9, col: 6}},
    {kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 9, col: 7}},
  ]);
  expect([4, 5, 6, 7].map(col => read(rt, 9, col)?.list)).toEqual([
    {values: ["L10", "L11", "L12"]}, {values: ["a", "H11", "H12"]}, {values: ["L1", "L2", "L3"]}, {values: ["a", "b", "c"]},
  ]);
  expect(await rt.execute({kind: "cells.write", sheetId: id, writes: [{row: 9, col: 4, input: "a"}]})).toMatchObject({status: "rejected", validation: [{allowedValues: ["L10", "L11", "L12"]}]});
  const document = rt.snapshot().document();
  await rt.restore(history, "undo"); expect(read(rt, 9, 4)).toBeNull();
  await rt.restore(history, "redo"); expect(rt.snapshot().document()).toEqual(document);
  expect(read(rt, 9, 4)?.list).toEqual({values: ["L10", "L11", "L12"]});
});
it("dvl copies non-anchor and distant cells and breaks references at the grid edge", async () => {
  const rt = await fixture();
  for (const [from, target] of [[area(1, 0), {row: 19, col: 0}], [area(0, 0), {row: 0, col: 25}], [area(0, 0), {row: 1048575, col: 0}]] as const)
    await commit(rt, {kind: "range.paste", source: rt.snapshot().captureRange(id, from), targetSheetId: id, targetStart: target});
  expect(read(rt, 19)?.rule.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=H20:H22"}, formulaAnchor: {row: 19, col: 0}});
  expect(read(rt, 0, 25)?.rule.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=AG1:AG3"}, formulaAnchor: {row: 0, col: 25}});
  // Owner decision: break at the worksheet edge; Excel wraps to H1048576:H2.
  expect(read(rt, 1048575)?.list).toEqual({values: [], error: "deletedRange"});
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(rt.snapshot().document())), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); expect(loaded.runtime.snapshot().document()).toEqual(rt.snapshot().document());
});
it("dvl b P2 rebinds sheet-less relative and absolute copies to the destination", async () => {
  const rt = await fixture(); await reference(rt, 3, "=$H$1:$H$3");
  await commit(rt, {kind: "sheet.create", name: "Sheet2"});
  await commit(rt, {kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 1, col: 8, input: "I2"}, {row: 2, col: 8, input: "I3"}, {row: 3, col: 8, input: "I4"},
    {row: 0, col: 7, input: "other H1"}, {row: 1, col: 7, input: "other H2"}, {row: 2, col: 7, input: "other H3"},
  ]});
  await commit(rt, {kind: "range.paste", source: rt.snapshot().captureRange(id, area(0, 0)), targetSheetId: "sheet-2", targetStart: {row: 1, col: 1}});
  expect(read(rt, 1, 1, "sheet-2")?.list).toEqual({values: ["I2", "I3", "I4"]});
  expect(read(rt, 1, 1, "sheet-2")?.rule.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=I2:I4"}, formulaAnchor: {row: 1, col: 1}});
  await commit(rt, {kind: "range.paste", source: rt.snapshot().captureRange(id, area(0, 3)), targetSheetId: "sheet-2", targetStart: {row: 1, col: 1}});
  expect(read(rt, 1, 1, "sheet-2")?.list).toEqual({values: ["other H1", "other H2", "other H3"]});
});
it.each([
  ["P5a insert source cell", {kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 7)}, [0, 1, 2], [["a", "b", "c"], ["b", "c", "d"], ["c", "d", "e"]], ["=H1:H4", "=H3:H5", "=H4:H6"]],
  ["P5b insert rule cell", {kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 0)}, [0, 1, 2, 3], [["a", "b", "c"], ["b", "c", "d"], ["b", "c", "d"], ["c", "d", "e"]], ["=H1:H3", "=H2:H4", "=H2:H4", "=H3:H5"]],
  ["P5c insert row", {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 1, count: 1}, [0, 2, 3], [["a", "b", "c"], ["b", "c", "d"], ["c", "d", "e"]], ["=H1:H4", "=H3:H5", "=H4:H6"]],
  ["P5d delete row", {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "delete", index: 1, count: 1}, [0, 1], [["a", "c"], ["c", "d", "e"]], ["=H1:H2", "=H2:H4"]],
] as const)("dvl b %s preserves Excel per-cell lists and history", async (_name, command, rows, values, formulas) => {
  const rt = await fixture(), before = rt.snapshot().document(), history = await commit(rt, command);
  expect(rows.map(row => read(rt, row)?.list?.values)).toEqual(values);
  expect(rows.map(row => formulaAt(rt, row))).toEqual(formulas);
  const after = rt.snapshot().document();
  await rt.restore(history, "undo"); expect(rt.snapshot().document()).toEqual(before);
  await rt.restore(history, "redo"); expect(rt.snapshot().document()).toEqual(after);
});

function formulaAt(rt: WorkbookRuntime, row: number, col = 0, sheetId = id) {
  const rule = read(rt, row, col, sheetId)!.rule;
  const runs = expandRuns(rt.snapshot().serializationReadModel().ruleFormulaRuns({sheetId, ruleId: rule.id, family: "validation", maxRuns: 100}));
  if (runs) return runs.find(run => run.cell.row === row && run.cell.col === col)!.formulas[0].input;
  if (rule.condition.kind !== "list" || rule.condition.source.kind !== "reference") throw Error("Expected reference");
  return translateFormulaReferences(rule.condition.source.formula, row - rule.condition.formulaAnchor!.row, col - rule.condition.formulaAnchor!.col);
}
it("dvl b P4 fill equals copy, and P6 sort retains each cell's list", async () => {
  const rt = await fixture();
  await commit(rt, {kind: "range.fill", sheetId: id, range: area(0, 0, 5), options: {kind: "copy", direction: "down"}});
  expect([formulaAt(rt, 3), formulaAt(rt, 5)]).toEqual(["=H4:H6", "=H6:H8"]);
  expect([read(rt, 3)?.list, read(rt, 5)?.list]).toEqual([{values: ["d", "e", "f"]}, {values: ["f", "g", "h"]}]);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "c"}, {row: 1, col: 0, input: "b"}, {row: 2, col: 0, input: "e"}]});
  await commit(rt, {kind: "range.sort", sheetId: id, range: area(0, 0, 2), hasHeaders: false, keys: [{kind: "value", col: 0, order: "asc"}]});
  expect([0, 1, 2].map(row => read(rt, row)?.list)).toEqual([{values: ["a", "b", "c"]}, {values: ["b", "c", "d"]}, {values: ["c", "d", "e"]}]);
});
it("keeps P5b diverged lists on their cells through sort, history and native reload", async () => {
  const rt = await fixture();
  await commit(rt, {kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 0)});
  await commit(rt, {kind: "cells.write", sheetId: id, writes: ["c", "d", "b", "e"].map((input, row) => ({row, col: 0, input}))});
  const lists = (runtime: WorkbookRuntime) => [0, 1, 2, 3].map(row => read(runtime, row)?.list);
  const before = rt.snapshot().document();
  expect(lists(rt)).toEqual([{values: ["a", "b", "c"]}, {values: ["b", "c", "d"]}, {values: ["b", "c", "d"]}, {values: ["c", "d", "e"]}]);
  const history = await commit(rt, {kind: "range.sort", sheetId: id, range: area(0, 0, 3), hasHeaders: false, keys: [{kind: "value", col: 0, order: "asc"}]});
  expect([0, 1, 2, 3].map(row => rt.snapshot().cell(id, {row, col: 0})?.value)).toEqual(["b", "c", "d", "e"]);
  const expected = [{values: ["a", "b", "c"]}, {values: ["b", "c", "d"]}, {values: ["b", "c", "d"]}, {values: ["c", "d", "e"]}];
  expect(lists(rt)).toEqual(expected);
  expect([0, 1, 2, 3].map(row => formulaAt(rt, row))).toEqual(["=H1:H3", "=H2:H4", "=H2:H4", "=H3:H5"]);
  expect(rt.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
  const after = rt.snapshot().document();
  await rt.restore(history, "undo"); expect(rt.snapshot().document()).toEqual(before);
  expect(lists(rt)).toEqual([{values: ["a", "b", "c"]}, {values: ["b", "c", "d"]}, {values: ["b", "c", "d"]}, {values: ["c", "d", "e"]}]);
  await rt.restore(history, "redo"); expect(rt.snapshot().document()).toEqual(after); expect(lists(rt)).toEqual(expected);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); expect(loaded.runtime.snapshot().document()).toEqual(after); expect(lists(loaded.runtime)).toEqual(expected);
});
it("dvl c P6b keeps validation per cell on sort, undo, redo and native reload", async () => {
  const rt = await fixture();
  await commit(rt, {kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 0)});
  await commit(rt, {kind: "cells.write", sheetId: id, writes: ["c", "d", "b", "e"].map((input, row) => ({row, col: 0, input}))});
  const before = rt.snapshot().document(), rules = before.sheets[id].dataValidationRules;
  const history = await commit(rt, {kind: "range.sort", sheetId: id, range: area(0, 0, 3), hasHeaders: false, keys: [{kind: "value", col: 0, order: "asc"}]});
  expect(rt.snapshot().document().sheets[id].dataValidationRules).toBe(rules);
  expect(rules).toHaveLength(1);
  expect([0, 1, 2, 3].map(row => rt.snapshot().cell(id, {row, col: 0})?.value)).toEqual(["b", "c", "d", "e"]);
  const check = (runtime: WorkbookRuntime) => {
    expect([0, 1, 2, 3].map(row => formulaAt(runtime, row))).toEqual(["=H1:H3", "=H2:H4", "=H2:H4", "=H3:H5"]);
    // H1:H6 = a..f: the inserted rule cell and old A2 both resolve H2:H4.
    expect([0, 1, 2, 3].map(row => read(runtime, row)?.list)).toEqual([
      {values: ["a", "b", "c"]}, {values: ["b", "c", "d"]}, {values: ["b", "c", "d"]}, {values: ["c", "d", "e"]},
    ]);
  };
  check(rt); const after = rt.snapshot().document();
  await rt.restore(history, "undo"); expect(rt.snapshot().document()).toEqual(before); check(rt);
  await rt.restore(history, "redo"); expect(rt.snapshot().document()).toEqual(after); check(rt);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); expect(loaded.runtime.snapshot().document()).toEqual(after); check(loaded.runtime);
});
it("dvl c P6c keeps a uniform relative list on its cells", async () => {
  const rt = await fixture();
  await commit(rt, {kind: "dataValidation.clearRanges", sheetId: id, ranges: [area(0, 0, 2)]});
  await commit(rt, {kind: "cells.write", sheetId: id, writes: ["d", "c", "b", "a"].map((input, row) => ({row, col: 0, input}))});
  await reference(rt, 0, "=H1:H3", 3);
  const rules = rt.snapshot().document().sheets[id].dataValidationRules;
  await commit(rt, {kind: "range.sort", sheetId: id, range: area(0, 0, 3), hasHeaders: false, keys: [{kind: "value", col: 0, order: "asc"}]});
  expect(rt.snapshot().document().sheets[id].dataValidationRules).toBe(rules); expect(rules).toHaveLength(1);
  expect([0, 1, 2, 3].map(row => rt.snapshot().cell(id, {row, col: 0})?.value)).toEqual(["a", "b", "c", "d"]);
  expect([0, 1, 2, 3].map(row => formulaAt(rt, row))).toEqual(["=H1:H3", "=H2:H4", "=H3:H5", "=H4:H6"]);
  expect([0, 1, 2, 3].map(row => read(rt, row)?.list?.values)).toEqual([["a", "b", "c"], ["b", "c", "d"], ["c", "d", "e"], ["d", "e", "f"]]);
});

it("sorts a uniform region identically with and without divergence elsewhere in the rule", async () => {
  const mixed = createWorkbookRuntime({rows: 100, cols: 10}, () => {});
  const uniform = createWorkbookRuntime({rows: 100, cols: 10}, () => {});
  runtimes.push(mixed, uniform);
  for (const rt of [mixed, uniform]) {
    await commit(rt, {kind: "cells.write", sheetId: id, writes: ["a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "k", "l", "m", "n", "o"].map((input, row) => ({row, col: 7, input}))});
    await commit(rt, {kind: "dataValidation.create", sheetId: id, definition: {
      ranges: rt === mixed ? [area(0, 0, 2), area(9, 0, 12)] : [area(10, 0, 13)],
      condition: {kind: "list", source: {kind: "reference", formula: rt === mixed ? "=H1:H3" : "=H10:H12"},
        formulaAnchor: {row: rt === mixed ? 0 : 10, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
  }
  await commit(mixed, {kind: "range.shiftCells", sheetId: id, axis: "row", operation: "insert", range: area(1, 0)});
  expect([0, 1, 2, 3].map(row => formulaAt(mixed, row))).toEqual(["=H1:H3", "=H2:H4", "=H2:H4", "=H3:H5"]);
  const lists = (rt: WorkbookRuntime) => [10, 11, 12, 13].map(row => read(rt, row)?.list);
  const expected = [{values: ["j", "k", "l"]}, {values: ["k", "l", "m"]}, {values: ["l", "m", "n"]}, {values: ["m", "n", "o"]}];
  for (const rt of [mixed, uniform]) {
    expect(rt.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
    expect([10, 11, 12, 13].map(row => formulaAt(rt, row))).toEqual(["=H10:H12", "=H11:H13", "=H12:H14", "=H13:H15"]);
    expect(lists(rt)).toEqual(expected);
    await commit(rt, {kind: "cells.write", sheetId: id, writes: ["k", "l", "m", "n"].map((input, offset) => ({row: 10 + offset, col: 0, input}))});
    await commit(rt, {kind: "range.sort", sheetId: id, range: area(10, 0, 13), hasHeaders: false, keys: [{kind: "value", col: 0, order: "desc"}]});
    expect([10, 11, 12, 13].map(row => rt.snapshot().cell(id, {row, col: 0})?.value)).toEqual(["n", "m", "l", "k"]);
    expect([10, 11, 12, 13].map(row => formulaAt(rt, row))).toEqual(["=H10:H12", "=H11:H13", "=H12:H14", "=H13:H15"]);
    expect(lists(rt)).toEqual(expected);
    expect(rt.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
  }
  expect(lists(mixed)).toEqual(lists(uniform));
});
it("copies relative range documents and Validation-only offsets like in-workbook copies", async () => {
  const rt = await fixture(), captured = rt.snapshot().captureRange(id, area(0, 0, 2));
  const portable = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(captured))));
  await commit(rt, {kind: "range.paste", source: portable, targetSheetId: id, targetStart: {row: 9, col: 4}});
  expect([9, 10, 11].map(row => formulaAt(rt, row, 4))).toEqual(["=L10:L12", "=L11:L13", "=L12:L14"]);
  await commit(rt, {kind: "range.pasteSpecial", sources: [captured], targetSheetId: id, targetRange: area(9, 5, 11),
    options: {mode: "validation", operation: "none", transpose: false, skipBlanks: false}});
  expect([9, 10, 11].map(row => formulaAt(rt, row, 5))).toEqual(["=M10:M12", "=M11:M13", "=M12:M14"]);
  expect(rt.snapshot().sheet(id).dataValidationRules).toHaveLength(3);
});
it("keeps missing qualified-sheet rules on portable paste", async () => {
  const rt = await fixture(); await reference(rt, 0, "=Data!$H$1:$H$3");
  const source = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(rt.snapshot().captureRange(id, area(0, 0))))));
  const other = createWorkbookRuntime({rows: 20, cols: 20}, () => {}); runtimes.push(other);
  await commit(other, {kind: "range.paste", source, targetSheetId: id, targetStart: {row: 9, col: 4}});
  expect(read(other, 9, 4)?.list).toEqual({values: [], error: "missingSheet"});
  expect(other.snapshot().sheet(id).dataValidationRules).toHaveLength(1);
});
it("renames, deletes and never resurrects qualified sources; duplicates sheet-less sources", async () => {
  const rt = await fixture(); await commit(rt, {kind: "sheet.create", name: "Data"});
  await commit(rt, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 1, col: 7, input: "remote"}]});
  await reference(rt, 0, "=Data!$H$1:$H$3");
  await commit(rt, {kind: "sheet.rename", sheetId: "sheet-2", name: "My Data"});
  expect(read(rt, 0)?.rule.condition).toEqual({kind: "list", source: {kind: "reference", formula: "='My Data'!$H$1:$H$3"}, formulaAnchor: {row: 0, col: 0}});
  expect(read(rt, 1)?.list).toEqual({values: ["remote"]});
  await commit(rt, {kind: "sheet.delete", sheetId: "sheet-2"});
  await commit(rt, {kind: "sheet.create", name: "My Data"});
  expect(read(rt, 0)?.list).toEqual({values: [], error: "deletedRange"});
  await reference(rt, 0, "=H1:H3");
  await commit(rt, {kind: "sheet.duplicate", sheetId: id, beforeSheetId: null});
  expect(read(rt, 1, 0, "sheet-4")?.list).toEqual({values: ["b", "c", "d"]});
  await commit(rt, {kind: "cells.write", sheetId: "sheet-4", writes: [{row: 1, col: 7, input: "duplicate only"}]});
  expect(read(rt, 1, 0, "sheet-4")?.list).toEqual({values: ["duplicate only", "c", "d"]});
  expect(read(rt, 1)?.list).toEqual({values: ["b", "c", "d"]});
});
it.each(["=#REF!", "='Sheet 2'!#REF!"])("persists broken source %s through native, range documents and message-only updates", async formula => {
  const rt = await fixture(); await reference(rt, 0, formula);
  const {id: ruleId, formulaBindings: _bindings, ...definition} = read(rt, 0)!.rule;
  await commit(rt, {kind: "dataValidation.update", sheetId: id, ruleId, definition: {...definition, errorMessage: {message: "Choose again"}}});
  const document = rt.snapshot().document(), loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); expect(loaded.runtime.snapshot().document()).toEqual(document);
  expect(read(loaded.runtime, 1)?.list).toEqual({values: [], error: "deletedRange"});
  const source = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(rt.snapshot().captureRange(id, area(0, 0))))));
  await commit(rt, {kind: "range.paste", source, targetSheetId: id, targetStart: {row: 9, col: 4}});
  expect(read(rt, 9, 4)?.list).toEqual({values: [], error: "deletedRange"});
});
it("reads live source values from each snapshot and preserves native relative formulas exactly", async () => {
  const rt = await fixture();
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "b"}]});
  const before = rt.snapshot();
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 1, col: 7, input: "new"}]});
  expect(before.dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: ["a", "b", "c"]});
  expect(read(rt, 0)?.list).toEqual({values: ["a", "new", "c"]});
  expect(rt.snapshot().cell(id, {row: 0, col: 0})?.value).toBe("b");
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(rt.snapshot().document())), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); expect(loaded.runtime.snapshot().document()).toEqual(rt.snapshot().document());
  expect(read(loaded.runtime, 1)?.list).toEqual({values: ["new", "c", "d"]});
});
it("deleting every source row produces deletedRange", async () => {
  const rt = await fixture(); await reference(rt, 0, "=$H$1:$H$3");
  await commit(rt, {kind: "range.shiftCells", sheetId: id, range: area(0, 7, 2), axis: "row", operation: "delete"});
  expect(read(rt, 0)?.list).toEqual({values: [], error: "deletedRange"});
});

it.each(["=SUM(H1:H3)", "=Choices", "=H1:H3,J1:J3", "=Sheet1:Sheet2!H1", "='Sheet1:Sheet2'!H1", "=Table1[Column]", "=42", "=H1+H2", "=H0", "=XFE1"])("rejects list-source grammar %s at commands, native decode and normalize", async formula => {
  const rt = await fixture(), before = rt.snapshot();
  const definition = {ranges: [area(0, 0)], condition: {kind: "list" as const, source: {kind: "reference" as const, formula}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject" as const};
  expect(await rt.execute({kind: "dataValidation.create", sheetId: id, definition})).toMatchObject({status: "rejected", code: "invalidDataValidation"});
  expect(rt.snapshot()).toBe(before);
  const document = JSON.parse(JSON.stringify(before.document())); document.sheets[id].dataValidationRules[0].condition.source.formula = formula;
  expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  expect(normalizeDataValidationRule(definition)).toBeNull();
});
it("rejects absent reference anchors at command and decode boundaries and normalizes an implicit anchor", async () => {
  const rt = await fixture(), before = rt.snapshot();
  const definition = {ranges: [area(2, 3, 4)], condition: {kind: "list" as const, source: {kind: "reference" as const, formula: "=H1:H3"}}, allowBlank: true, invalidBehavior: "reject" as const};
  expect(await rt.execute({kind: "dataValidation.create", sheetId: id, definition})).toMatchObject({status: "rejected", code: "invalidDataValidation"});
  expect(rt.snapshot()).toBe(before);
  const document = JSON.parse(JSON.stringify(before.document())); delete document.sheets[id].dataValidationRules[0].condition.formulaAnchor;
  expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  expect(normalizeDataValidationRule(definition)?.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 2, col: 3}});
});
it.each([id, "sheet-2"])("fc2 packed filtered copy to %s preserves per-cell relative offsets and fixed absolute lists", async target => {
  const rt = await fixture();
  if (target !== id) {
    await commit(rt, {kind: "sheet.create", name: "Sheet2"});
    await commit(rt, {kind: "cells.write", sheetId: target, writes: ["a", "b", "c"].map((input, row) => ({row, col: 7, input}))});
  }
  await commit(rt, {kind: "cells.write", sheetId: target, writes: ["j", "k", "l", "m", "n"].map((input, offset) => ({row: 9 + offset, col: 7, input}))});
  await commit(rt, {kind: "cells.write", sheetId: id, writes: ["header", "x", "y", "x", "y", "x"].map((input, row) => ({row, col: 2, input}))});
  for (const [col, formula] of [[0, "=H2:H4"], [1, "=$H$1:$H$3"]] as const)
    await commit(rt, {kind: "dataValidation.apply", sheetId: id, definition: {ranges: [area(1, col, 5)], condition: {kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 1, col}}, allowBlank: true, invalidBehavior: "reject"}});
  await commit(rt, {kind: "filter.set", target: {kind: "range", sheetId: id}, range: area(0, 0, 5, 2), criteria: {2: {type: "equals", value: "x"}}});
  const source = rt.snapshot().captureRange(id, area(1, 0, 5, 2), {visibleCellsInFilterMode: true});
  await commit(rt, {kind: "range.paste", source, targetSheetId: target, targetStart: {row: 9, col: 0}});
  expect([9, 10, 11].map(row => formulaAt(rt, row, 0, target))).toEqual(["=H10:H12", "=H11:H13", "=H12:H14"]);
  expect([9, 10, 11].map(row => read(rt, row, 0, target)?.list)).toEqual([{values: ["j", "k", "l"]}, {values: ["k", "l", "m"]}, {values: ["l", "m", "n"]}]);
  expect([9, 10, 11].map(row => formulaAt(rt, row, 1, target))).toEqual(["=$H$1:$H$3", "=$H$1:$H$3", "=$H$1:$H$3"]);
  expect([9, 10, 11].map(row => read(rt, row, 1, target)?.list)).toEqual([{values: ["a", "b", "c"]}, {values: ["a", "b", "c"]}, {values: ["a", "b", "c"]}]);
});
it("validates a 10k-cell paste against an absolute list under default limits", async () => {
  const rt = createWorkbookRuntime({rows: 10000, cols: 10}, () => {}); runtimes.push(rt);
  await commit(rt, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 7, input: "allowed"}, ...Array.from({length: 10000}, (_, row) => ({row, col: 1, input: "allowed"}))]});
  await reference(rt, 0, "=$H$1:$H$3", 9999);
  await commit(rt, {kind: "range.pasteSpecial", sources: [rt.snapshot().captureRange(id, area(0, 1, 9999))], targetSheetId: id, targetRange: area(0, 0, 9999),
    options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}});
  const cells = rt.snapshot().cells(id, area(0, 0, 9999));
  expect(cells).toHaveLength(10000); expect(new Set(cells.map(entry => entry.cell.value))).toEqual(new Set(["allowed"]));
  expect(read(rt, 9999)?.list).toEqual({values: ["allowed"]});
});

it("keeps collapsed reference-rule documents JSON-exact after structure and move", async () => {
  const rt = await fixture(); await reference(rt, 0, "=$H$1:$H$3");
  await commit(rt, {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 1, count: 1});
  expect(Object.hasOwn(read(rt, 0)!.rule, "formulaBindings")).toBe(false);
  expect(rt.snapshot().document()).toEqual(JSON.parse(JSON.stringify(rt.snapshot().document())));
  await commit(rt, {kind: "range.move", sourceSheetId: id, sourceRange: area(0, 7, 3), targetSheetId: id, targetStart: {row: 0, col: 8}});
  expect(Object.hasOwn(read(rt, 0)!.rule, "formulaBindings")).toBe(false);
  expect(rt.snapshot().document()).toEqual(JSON.parse(JSON.stringify(rt.snapshot().document())));
  expect(read(rt, 0)?.list).toEqual({values: ["a", "b", "c"]});
});
