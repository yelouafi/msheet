import {expect, it} from "vitest";
import {WHOLE_AXIS_END} from "@msheet/core/cell-address";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from "../index";
import {AXIS_PASTE_EDGE_MESSAGE} from "../features/whole-axis-ranges";
import {planBlankTransferFormats} from "../features/blank-transfer-formats";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

const id = "sheet-1", other = "sheet-2";
const Y = {bgColor: "#ffff00"}, B = {bgColor: "#0000ff"}, G = {bgColor: "#00ff00"}, R = {bgColor: "#ff0000"}, M = {bgColor: "#ff00ff"};
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const column = (col: number, end = col) => area(0, col, WHOLE_AXIS_END.row, end);
const row = (r: number) => area(r, 0, r, WHOLE_AXIS_END.col);
const whole = area(0, 0, WHOLE_AXIS_END.row, WHOLE_AXIS_END.col);
const record = (r: number, c: number, format?: object, input = "") => ({row: r, col: c,
  data: {content: {kind: "literal" as const, input, value: input || null}, ...(format === undefined ? {} : {format})}});
function document(): WorkbookDocument {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  const doc = JSON.parse(JSON.stringify(runtime.snapshot().document())); runtime.dispose();
  doc.sheets[id].columnFormats = [{start: 2, end: 2, format: Y}];
  doc.sheets[id].rowFormats = [{start: 3, end: 3, format: B}];
  doc.sheets[id].cells = [record(1, 2, undefined, "c2")];
  doc.sheets[other] = {...doc.sheets[id], id: other, name: "Sheet2", cells: []};
  delete doc.sheets[other].columnFormats; delete doc.sheets[other].rowFormats;
  doc.sheetOrder.push(other);
  doc.results.cells[other] = []; doc.results.formulaEvaluations[other] = []; doc.results.filteredRows[other] = {};
  return doc;
}
function load(doc: unknown = document(), calculationLimits = {}) {
  const result = loadWorkbookRuntime(doc, {calculationLimits, resultAgreement: "recompute"}, error => {throw error;});
  if (result.status !== "loaded") throw Error(result.message);
  return result.runtime;
}
type Runtime = ReturnType<typeof load>;
const sheet = (runtime: Runtime, sheetId = id) => runtime.snapshot().document().sheets[sheetId];
const read = (runtime: Runtime, r: number, c: number, sheetId = id) => runtime.snapshot().authoredFormat(sheetId, {row: r, col: c});
const move = (runtime: Runtime, sourceRange = column(2), r = 0, c = 5, targetSheetId = id) =>
  runtime.execute({kind: "range.move", sourceSheetId: id, sourceRange, targetSheetId, targetStart: {row: r, col: c}});

it("B5 moves column ownership, keeps row crossings and leaves no source records", async () => {
  const runtime = load();
  try {
    expect((await move(runtime)).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toEqual([{start: 5, end: 5, format: Y}]);
    expect(runtime.snapshot().cell(id, {row: 1, col: 5})?.value).toBe("c2");
    expect(read(runtime, 9, 5)).toEqual(Y); expect(read(runtime, 3, 5)).toEqual(B);
    expect(read(runtime, 9, 2)).toBeUndefined(); expect(read(runtime, 3, 2)).toEqual(B);
    expect(runtime.snapshot().cell(id, {row: 1, col: 2})).toBeUndefined();
    expect(sheet(runtime).cells.filter(cell => cell.col === 5)).toHaveLength(1);
    expect(sheet(runtime).cells.filter(cell => cell.col === 2)).toHaveLength(0);
  } finally {runtime.dispose();}
});
it("finite grid-spanning cut keeps column runs and whole-column references finite", async () => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 9, input: "=SUM(C:C)"}]});
    expect((await move(runtime, area(0, 2, 99, 2))).status).toBe("committed");
    expect(runtime.snapshot().cell(id, {row: 1, col: 9})?.input).toBe("=SUM(C:C)");
    expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 2, format: Y}]);
    expect(read(runtime, 9, 2)).toEqual(Y); expect(read(runtime, 9, 5)).toEqual(Y);
    expect(sheet(runtime).cells.find(cell => cell.row === 9 && cell.col === 5)?.data.format).toEqual(Y);
  } finally {runtime.dispose();}
});
it("B7 removes the source row run so remaining column formats fall through", async () => {
  const doc = document();
  doc.sheets[id] = {...doc.sheets[id], columnFormats: [{start: 5, end: 5, format: Y}], rowFormats: [{start: 11, end: 11, format: M}], cells: []};
  const runtime = load(doc);
  try {
    expect((await move(runtime, row(11), 14, 0)).status).toBe("committed");
    expect(sheet(runtime).rowFormats).toEqual([{start: 14, end: 14, format: M}]);
    expect([read(runtime, 14, 0), read(runtime, 14, 5), read(runtime, 11, 0), read(runtime, 11, 5)]).toEqual([M, M, undefined, Y]);
    expect(sheet(runtime).cells).toHaveLength(0);
  } finally {runtime.dispose();}
});
it("refuses non-edge axis moves atomically and treats the same position as unchanged", async () => {
  const runtime = load();
  try {
    const before = runtime.snapshot().document();
    for (const [range, r, c] of [[column(2), 4, 7], [row(11), 14, 1], [whole, 0, 1]] as const) {
      expect(await move(runtime, range, r, c)).toMatchObject({status: "rejected", code: "invalidRangeMove", message: AXIS_PASTE_EDGE_MESSAGE});
      expect(runtime.snapshot().document()).toEqual(before);
    }
    expect(await move(runtime, column(2), 0, 2)).toMatchObject({status: "unchanged"});
    expect(await move(runtime, whole, 0, 0)).toMatchObject({status: "unchanged"});
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
it.each(["right", "left"] as const)("overlapping columns %s remove PRE ownership before installing", async direction => {
  const doc = document(), left = direction === "right" ? 2 : 3, target = direction === "right" ? 3 : 2;
  doc.sheets[id] = {...doc.sheets[id], columnFormats: [{start: left, end: left, format: Y}, {start: left + 1, end: left + 1, format: G},
    {start: left + 2, end: left + 2, format: R}], cells: [record(1, left, undefined, "c2"), record(4, left + 2, undefined, "e5")]};
  const runtime = load(doc);
  try {
    expect((await move(runtime, column(left, left + 2), 0, target)).status).toBe("committed");
    expect(sheet(runtime).columnFormats).toEqual(direction === "right"
      ? [{start: 3, end: 3, format: Y}, {start: 4, end: 4, format: G}, {start: 5, end: 5, format: R}]
      : [{start: 2, end: 2, format: Y}, {start: 3, end: 3, format: G}, {start: 4, end: 4, format: R}]);
    expect(read(runtime, 9, direction === "right" ? 2 : 5)).toBeUndefined();
    expect(runtime.snapshot().cell(id, {row: 1, col: target})?.value).toBe("c2");
    expect(runtime.snapshot().cell(id, {row: 4, col: target + 2})?.value).toBe("e5");
    expect(runtime.snapshot().cell(id, {row: 4, col: target + 1})).toBeUndefined();
    expect(sheet(runtime).cells).toHaveLength(2);
  } finally {runtime.dispose();}
});
it("P-X1 carries cross-sheet row crossings using PRE source and POST destination, with exact undo/redo", async () => {
  const runtime = load();
  try {
    const before = runtime.snapshot().document(), result = await move(runtime, column(2), 0, 7, other);
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
    expect(sheet(runtime, other).columnFormats).toEqual([{start: 7, end: 7, format: Y}]);
    expect(sheet(runtime, other).cells).toEqual([record(1, 7, undefined, "c2"), record(3, 7, B)]);
    expect(read(runtime, 9, 7, other)).toEqual(Y);
    expect(sheet(runtime).columnFormats).toBeUndefined();
    expect([read(runtime, 3, 2), read(runtime, 9, 2)]).toEqual([B, undefined]);
    expect(sheet(runtime).cells).toHaveLength(0);
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("union footprint clears taller target records and DV while retaining its grid", async () => {
  const doc = document();
  doc.sheets[other] = {...doc.sheets[other], gridRows: 200, columnFormats: [{start: 7, end: 7, format: G}],
    cells: [record(149, 7, undefined, "old"), record(159, 7, R)]};
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: other, definition: {ranges: [area(149, 7, 159, 7)],
      condition: {kind: "list", source: {kind: "literal", values: ["old"]}}, allowBlank: true, invalidBehavior: "warn"}})).status).toBe("committed");
    expect(await move(runtime, column(2), 0, 7, other)).toMatchObject({status: "committed"});
    expect(sheet(runtime, other).gridRows).toBe(200);
    expect(runtime.snapshot().cell(other, {row: 149, col: 7})).toBeUndefined();
    expect(read(runtime, 159, 7, other)).toEqual(Y);
    expect(sheet(runtime, other).cells).toHaveLength(2);
    expect(sheet(runtime, other).dataValidationRules).toEqual([]);
  } finally {runtime.dispose();}
});
it("grows a shorter target to the source grid without growing the source", async () => {
  const doc = document(); doc.sheets[other] = {...doc.sheets[other], gridRows: 50};
  const runtime = load(doc);
  try {
    expect((await move(runtime, column(2), 0, 7, other)).status).toBe("committed");
    expect(sheet(runtime, other).gridRows).toBe(100); expect(sheet(runtime).gridRows).toBe(100);
  } finally {runtime.dispose();}
});
it("carries row partitions beyond the grid and grows only to written records", async () => {
  const doc = document(); doc.sheets[id] = {...doc.sheets[id], rowFormats: [{start: 500, end: 500, format: B}]};
  const runtime = load(doc);
  try {
    expect((await move(runtime, column(2), 0, 7, other)).status).toBe("committed");
    expect(sheet(runtime, other).cells).toEqual([record(1, 7, undefined, "c2"), record(500, 7, B)]);
    expect(sheet(runtime, other).gridRows).toBe(501); expect(sheet(runtime).gridRows).toBe(100);
    expect(sheet(runtime).cells).toHaveLength(0);
    expect(sheet(runtime).rowFormats).toEqual([{start: 500, end: 500, format: B}]);
  } finally {runtime.dispose();}
});
it.each([id, other])("preserves explicit-default row crossings when moving to %s", async target => {
  const doc = document(); doc.sheets[id] = {...doc.sheets[id], rowFormats: [{start: 5, end: 5, format: {}}]};
  const runtime = load(doc);
  try {
    expect((await move(runtime, column(2), 0, target === id ? 5 : 7, target)).status).toBe("committed");
    expect(sheet(runtime, target).cells).toEqual(target === id ? [record(1, 5, undefined, "c2")]
      : [record(1, 7, undefined, "c2"), record(5, 7, {})]);
    expect(read(runtime, 5, target === id ? 5 : 7, target)).toEqual({});
  } finally {runtime.dispose();}
});
it("K7 retains own-format records equal to the moved run", async () => {
  const doc = document(); doc.sheets[id] = {...doc.sheets[id], cells: [record(1, 2, undefined, "c2"), record(3, 2, Y)]};
  const runtime = load(doc);
  try {
    expect((await move(runtime)).status).toBe("committed");
    expect(sheet(runtime).cells).toEqual([record(1, 5, undefined, "c2"), record(3, 5, Y)]);
    expect(read(runtime, 3, 5)).toEqual(Y); expect(read(runtime, 3, 2)).toEqual(B);
  } finally {runtime.dispose();}
});
it("rewrites points, whole columns, past-grid references, overwritten references and names", async () => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: ["=C2", "=SUM(C:C)", "=C150", "=F5", "=SUM(F:F)"].map((input, row) => ({row, col: 9, input}))});
    await runtime.execute({kind: "name.setFormula", name: "Col", sheetId: id, baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!$C:$C"});
    expect((await move(runtime)).status).toBe("committed");
    expect([0, 1, 2, 3, 4].map(row => runtime.snapshot().cell(id, {row, col: 9})?.input)).toEqual(["=F2", "=SUM(F:F)", "=F150", "=#REF!", "=SUM(#REF!)"]);
    expect(Object.values(runtime.snapshot().document().namedRanges).map(name => name.refersTo)).toEqual(["=Sheet1!$F:$F"]);
  } finally {runtime.dispose();}
});
it("moves whole sheets across worksheets and rewrites third-sheet references", async () => {
  const doc = document(); doc.sheets["sheet-3"] = {...doc.sheets[other], id: "sheet-3", name: "Sheet3"}; doc.sheetOrder = [...doc.sheetOrder, "sheet-3"];
  doc.results.cells["sheet-3"] = []; doc.results.formulaEvaluations["sheet-3"] = []; doc.results.filteredRows = {...doc.results.filteredRows, "sheet-3": {}};
  const runtime = load(doc);
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-3", writes: [{row: 0, col: 0, input: "=Sheet1!C2"}]});
    expect((await move(runtime, whole, 0, 0, other)).status).toBe("committed");
    expect(sheet(runtime, other).columnFormats).toEqual([{start: 2, end: 2, format: Y}]);
    expect(sheet(runtime, other).rowFormats).toEqual([{start: 3, end: 3, format: B}]);
    expect(sheet(runtime, other).cells).toEqual([record(1, 2, undefined, "c2")]);
    expect(sheet(runtime).columnFormats).toBeUndefined(); expect(sheet(runtime).rowFormats).toBeUndefined(); expect(sheet(runtime).cells).toHaveLength(0);
    expect(runtime.snapshot().cell("sheet-3", {row: 0, col: 0})?.input).toBe("=Sheet2!C2");
  } finally {runtime.dispose();}
});
it("validation uses the prepared footprint rather than materializing a sentinel", async () => {
  const doc = document(); doc.sheets[other] = {...doc.sheets[other], gridRows: 50000};
  doc.sheets[id] = {...doc.sheets[id], rowFormats: undefined, cells: [record(1, 2, undefined, "c2"),
    {row: 2, col: 2, data: {content: {kind: "literal", input: "5", value: {kind: "number", value: 5}, source: {kind: "number", fractionDigits: 0, isPercent: false}}}},
    {row: 3, col: 2, data: {content: {kind: "literal", input: "20", value: {kind: "number", value: 20}, source: {kind: "number", fractionDigits: 0, isPercent: false}}}}]};
  const runtime = load(doc, {maxMaterializedCells: 1000}), finite = load(doc, {maxMaterializedCells: 1000});
  try {
    for (const host of [runtime, finite]) expect((await host.execute({kind: "dataValidation.create", sheetId: other, definition: {
      ranges: [area(1, 7, 4, 7)], allowBlank: true, invalidBehavior: "warn",
      condition: {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "literal", value: 1}, operand2: {kind: "literal", value: 10}}}})).status).toBe("committed");
    for (const host of [runtime, finite]) expect((await host.execute({kind: "dataValidation.create", sheetId: other, definition: {
      ranges: [area(0, 25)], allowBlank: true, invalidBehavior: "warn", condition: {kind: "boolean"}}})).status).toBe("committed");
    for (const host of [runtime, finite]) expect((await host.execute({kind: "dataValidation.create", sheetId: id, definition: {
      ranges: [area(1, 2, 3, 2)], allowBlank: true, invalidBehavior: "warn", condition: {kind: "number", mode: "wholeNumber", operator: "between",
        operand: {kind: "literal", value: 1}, operand2: {kind: "literal", value: 10}}}})).status).toBe("committed");
    const result = await move(runtime, column(2), 0, 7, other), comparison = await move(finite, area(1, 2, 3, 2), 1, 7, other);
    expect(result.status).toBe("committed"); expect(comparison.status).toBe("committed");
    expect(result.validation).toEqual([
      {sheetId: other, row: 1, col: 7, ruleId: "rule-3", constraint: "wholeNumber", behavior: "warn"},
      {sheetId: other, row: 3, col: 7, ruleId: "rule-3", constraint: "wholeNumber", behavior: "warn"},
    ]);
    expect(result.validation).toEqual(comparison.validation);
    expect(sheet(runtime, other).cells).toHaveLength(3);
    expect(sheet(runtime, other).cells.map(cell => [cell.row, cell.col])).toEqual([[1, 7], [2, 7], [3, 7]]);
    expect(sheet(runtime, other).dataValidationRules?.map(rule => rule.ranges)).toEqual([[area(0, 25)], [area(1, 7, 3, 7)]]);
    expect(sheet(finite, other).dataValidationRules?.map(rule => rule.ranges)).toEqual([[area(4, 7)], [area(0, 25)], [area(1, 7, 3, 7)]]);
  } finally {runtime.dispose(); finite.dispose();}
});
it("partition cost rejects atomically below the blank area and commits above it", async () => {
  const doc = document(); doc.sheets[id] = {...doc.sheets[id], rowFormats: [{start: 10, end: 2009, format: B}]};
  // The first differing band has 2,000 blanks. Refuse before yielding even its
  // first record; a later editor/materialization charge cannot prove precharge.
  const work = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1000}));
  const blanks = planBlankTransferFormats({cells: null, columnFormats: [{start: 2, end: 2, format: Y}], rowFormats: doc.sheets[id].rowFormats},
    {cells: null, columnFormats: [{start: 7, end: 7, format: Y}]},
    {topLeft: {row: 0, col: 2}, bottomRight: {row: 1048575, col: 2}},
    {topLeft: {row: 0, col: 7}, bottomRight: {row: 1048575, col: 7}}, work);
  expect(() => blanks.next()).toThrow("Calculation limit exceeded: maxMaterializedCells");
  expect(work.remaining("maxCellReads")).toBe(5_000_000);
  for (const limit of [1000, 5000]) {
    const runtime = load(doc, {maxMaterializedCells: limit});
    try {
      const before = runtime.snapshot(), result = await move(runtime, column(2), 0, 7, other);
      if (limit === 1000) {
        expect(result).toMatchObject({status: "rejected", code: "calculationLimit"}); expect(runtime.snapshot()).toBe(before);
      } else {
        expect(result.status).toBe("committed");
        expect(sheet(runtime, other).cells).toHaveLength(2001);
        expect(sheet(runtime, other).cells.filter(cell => cell.data.format?.bgColor === "#0000ff")).toHaveLength(2000);
        expect(sheet(runtime, other).cells.find(cell => cell.row === 10)).toEqual(record(10, 7, B));
        expect(sheet(runtime, other).cells.find(cell => cell.row === 2009)).toEqual(record(2009, 7, B));
      }
    } finally {runtime.dispose();}
  }
});

it("retained numeric DV on J1 rewrites its whole-column operand and survives strict reload", async () => {
  const runtime = load();
  try {
    expect((await runtime.setFormulaFunctionPacks([aggregates])).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {
      ranges: [area(0, 9)], allowBlank: true, invalidBehavior: "warn",
      condition: {kind: "number", mode: "decimal", operator: "lessThan", operand: {kind: "formula", formula: "=SUM(C:C)"}},
    }})).status).toBe("committed");
    expect((await move(runtime)).status).toBe("committed");
    const exported = runtime.snapshot().document();
    const reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(exported)), {formulaFunctionPacks: [aggregates], resultAgreement: "strict"}, error => {throw error;});
    expect(reloaded.status).toBe("loaded");
    if (reloaded.status !== "loaded") throw Error(reloaded.message);
    try {
      for (const host of [runtime, reloaded.runtime]) {
        const rules = sheet(host).dataValidationRules;
        expect(rules).toHaveLength(1);
        expect(rules?.[0]).toMatchObject({id: "rule-1", ranges: [area(0, 9)], condition: {
          kind: "number", operand: {kind: "formula", formula: "=SUM(F:F)"}, formulaAnchor: {row: 0, col: 9},
        }});
        expect(sheet(host).columnFormats).toEqual([{start: 5, end: 5, format: Y}]);
      }
      expect(reloaded.runtime.snapshot().document()).toEqual(exported);
    } finally {reloaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("table-owned calculated column and custom total rewrite whole-column references without overrides after strict reload", async () => {
  const runtime = load();
  try {
    expect((await runtime.setFormulaFunctionPacks([aggregates])).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 2, input: "7"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId: id, name: "Outside", start: {row: 0, col: 9}, end: {row: 2, col: 10}})).status).toBe("committed");
    const table = runtime.snapshot().tables["table-1"];
    expect(table.columns).toHaveLength(2);
    expect((await runtime.execute({kind: "table.setColumnFormula", tableId: table.id, columnId: table.columns[0].id,
      formula: "=SUM(C:C)", overridePolicy: "replace"})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: table.id, visible: true})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.setColumnTotal", tableId: table.id, columnId: table.columns[1].id,
      total: {kind: "formula", formula: "=SUM(C:C)"}})).status).toBe("committed");
    expect((await move(runtime)).status).toBe("committed");
    const exported = runtime.snapshot().document();
    const reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(exported)), {formulaFunctionPacks: [aggregates], resultAgreement: "strict"}, error => {throw error;});
    expect(reloaded.status).toBe("loaded");
    if (reloaded.status !== "loaded") throw Error(reloaded.message);
    try {
      for (const host of [runtime, reloaded.runtime]) {
        const tables = host.snapshot().document().tables;
        expect(Object.keys(tables)).toEqual(["table-1"]);
        expect(tables["table-1"].range).toEqual(area(0, 9, 3, 10));
        expect(tables["table-1"].columns).toHaveLength(2);
        expect(tables["table-1"].columns[0].calculatedFormula).toBe("=SUM(F:F)");
        expect(tables["table-1"].columns[0].calculatedFormulaOverrides).toBeUndefined();
        expect(tables["table-1"].columns[1].total).toEqual({function: "none", customFormula: "=SUM(F:F)"});
        expect(tables["table-1"].columns[1].totalOverride).toBeUndefined();
        expect([host.snapshot().cell(id, {row: 1, col: 9})?.input, host.snapshot().cell(id, {row: 2, col: 9})?.input,
          host.snapshot().cell(id, {row: 3, col: 10})?.input]).toEqual(["=SUM(F:F)", "=SUM(F:F)", "=SUM(F:F)"]);
        expect([host.snapshot().cell(id, {row: 1, col: 9})?.value, host.snapshot().cell(id, {row: 2, col: 9})?.value,
          host.snapshot().cell(id, {row: 3, col: 10})?.value]).toEqual([{kind: "number", value: 7}, {kind: "number", value: 7}, {kind: "number", value: 7}]);
      }
      expect(reloaded.runtime.snapshot().document()).toEqual(exported);
    } finally {reloaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it.each([id, other])("refuses axis moves on protected %s without publishing", async protectedSheet => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "sheet.protect", sheetId: protectedSheet,
      definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await move(runtime, column(2), 0, 7, other)).toMatchObject({status: "rejected", code: "worksheetProtected",
      message: "Axis move is unavailable on protected worksheets."});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("refuses axis Insert Cut Cells explicitly and permits overwrite placement", async () => {
  const runtime = load();
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "range.move", sourceSheetId: id, sourceRange: column(2), targetSheetId: other,
      targetStart: {row: 0, col: 7}, targetPlacement: {kind: "insertCells", shift: "down"}})).toMatchObject({status: "rejected", code: "invalidRangeMove",
      message: "Insert Cut Cells is unavailable for whole rows, columns or sheets."});
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({kind: "range.move", sourceSheetId: id, sourceRange: column(2), targetSheetId: other,
      targetStart: {row: 0, col: 7}, targetPlacement: {kind: "overwrite"}})).status).toBe("committed");
    expect(sheet(runtime, other).columnFormats).toEqual([{start: 7, end: 7, format: Y}]);
  } finally {runtime.dispose();}
});
it("refuses destination Pivot intersections geometrically before cell enumeration", async () => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
      {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "7"}, {row: 2, col: 0, input: "B"},
      {row: 2, col: 1, input: "8"}, {row: 3, col: 0, input: "C"}, {row: 3, col: 1, input: "9"}]});
    expect((await runtime.execute({kind: "pivot.create", sheetId: other, name: "Report", anchor: {row: 1, col: 9},
      source: {kind: "range", sheetId: id, range: area(0, 0, 3, 1), fieldIds: ["group", "amount"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    expect(runtime.snapshot().pivotReports().map(report => report.range)).toEqual([area(1, 9, 5, 10)]);
    const before = runtime.snapshot();
    expect(await move(runtime, column(2), 0, 9, other)).toMatchObject({status: "rejected", code: "pivotResultCell"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("destination replacement removes absent source runs and pasted columns win row crossings", async () => {
  const doc = document();
  doc.sheets[other] = {...doc.sheets[other], columnFormats: [{start: 6, end: 9, format: G}], rowFormats: [{start: 5, end: 5, format: R}]};
  const runtime = load(doc);
  try {
    expect((await move(runtime, column(2, 3), 0, 7, other)).status).toBe("committed");
    expect(sheet(runtime, other).columnFormats).toEqual([{start: 6, end: 6, format: G}, {start: 7, end: 7, format: Y}, {start: 9, end: 9, format: G}]);
    expect(read(runtime, 9, 8, other)).toBeUndefined();
    expect(read(runtime, 5, 7, other)).toEqual(Y);
    expect(sheet(runtime, other).cells).toEqual([record(1, 7, undefined, "c2"), record(3, 7, B), record(3, 8, B), record(5, 7, Y), record(5, 8, {})]);
  } finally {runtime.dispose();}
});
it("moving an explicit-default row removes it at source and installs it at destination", async () => {
  const doc = document(); doc.sheets[id] = {...doc.sheets[id], columnFormats: [{start: 5, end: 5, format: Y}], rowFormats: [{start: 11, end: 11, format: {}}], cells: []};
  const runtime = load(doc);
  try {
    expect((await move(runtime, row(11), 14, 0)).status).toBe("committed");
    expect(sheet(runtime).rowFormats).toEqual([{start: 14, end: 14, format: {}}]);
    expect(read(runtime, 11, 5)).toEqual(Y); expect(read(runtime, 14, 5)).toEqual({});
    expect(sheet(runtime).cells).toHaveLength(0);
  } finally {runtime.dispose();}
});
it("keeps widths and heights unchanged pending S4c3", async () => {
  const doc = document(); doc.sheets[id] = {...doc.sheets[id], columnWidths: {2: 90, 5: 140}, rowHeights: {3: 30}};
  const runtime = load(doc);
  try {
    expect((await move(runtime)).status).toBe("committed");
    expect(sheet(runtime).columnWidths).toEqual({2: 90, 5: 140}); expect(sheet(runtime).rowHeights).toEqual({3: 30});
  } finally {runtime.dispose();}
});
it("moves hyperlinks, charts and Pivot sources with the decoded axis geometry", async () => {
  const doc = document();
  doc.sheets[other] = {...doc.sheets[other], cells: [{...record(0, 0, undefined, "link"), data: {
    ...record(0, 0, undefined, "link").data, hyperlink: {kind: "range", sheetId: id, range: area(149, 2)}}}]};
  doc.sheetObjects.chart = {id: "chart", name: "Chart", kind: "chart", sheetId: other, zIndex: 0,
    anchor: {cell: {row: 10, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type: "column", categorySource: {sheetId: id, range: area(49, 2)}}};
  doc.pivotSources.source = {id: "source", kind: "range", revision: 1, refreshPolicy: "manual", sheetId: id, range: area(49, 2), fieldIds: ["value"]};
  const runtime = load(doc);
  try {
    expect((await move(runtime)).status).toBe("committed");
    expect(runtime.snapshot().cell(other, {row: 0, col: 0})?.hyperlink).toEqual({kind: "range", sheetId: id, range: area(149, 5)});
    const after = runtime.snapshot().document();
    expect(Object.keys(after.sheetObjects)).toEqual(["chart"]);
    expect(after.sheetObjects.chart.chart?.categorySource).toEqual({sheetId: id, range: area(49, 5)});
    expect(Object.keys(after.pivotSources)).toEqual(["source"]);
    expect(after.pivotSources.source).toMatchObject({sheetId: id, range: area(49, 5)});
  } finally {runtime.dispose();}
});
