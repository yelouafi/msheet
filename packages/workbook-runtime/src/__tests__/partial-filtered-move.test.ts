import {labelToCoord} from "@msheet/core/cell-address";
import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const s = "sheet-1", options = {rows: 12, cols: 12, formulaFunctionPacks: [aggregates]};
const range = (row: number, col: number, lastRow = row, lastCol = col) => ({start: {row, col}, end: {row: lastRow, col: lastCol}});
const move: Extract<WorkbookCommand, {kind: "range.move"}> = {kind: "range.move", sourceSheetId: s, targetSheetId: s, sourceRange: range(1, 5, 1, 7), targetStart: {row: 3, col: 5}};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit;
}
async function fixture() {
  const runtime = createWorkbookRuntime(options, () => {});
  await commit(runtime, {kind: "sheet.rename", sheetId: s, name: "Orders"});
  await commit(runtime, {kind: "sheet.create", name: "Refs"});
  const rows = [["Label", "Qty", "Price", "Total"], ["Keep", "2", "5", "=F2*G2"],
    ["Drop", "4", "5", "=F3*G3"], ["Keep", "3", "7", "=F4*G4"], ["Drop", "5", "8", "=F5*G5"]];
  await commit(runtime, {kind: "cells.write", sheetId: s, writes: rows.flatMap((values, row) => values.map((input, i) => ({row, col: [0, 5, 6, 7][i], input})))
    .concat(["=SUM(H2:H5)", "=SUBTOTAL(9,H2:H5)", "=H2", "=H4", "=SUM(F2:H2)", "=SUM(F4:H4)"].map((input, row) => ({row, col: 9, input})))});
  await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 0, col: 0, input: "=SUM(Orders!$H$2:$H$5)"}, {row: 1, col: 0, input: "=Orders!H2"}, {row: 2, col: 0, input: "=Orders!H4"}]});
  return runtime;
}
// Excel 16.114, native cut/paste and Reapply, 2026-10-20. msheet already
// re-evaluates filters on every command; Excel's immediate stale visibility is
// not our oracle (>=20 yields 70 immediately, 60 after Reapply).
it.each(["none", "label", "value"] as const)("moves inside a filter body with %s criteria atomically", async criteria => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: s}, range: range(0, 0, 4, 7), hasHeaders: true,
      criteria: criteria === "none" ? {} : criteria === "label" ? {0: {type: "equals", value: "Keep"}} : {7: {type: "greaterThanOrEqual", value: 20}}});
    const before = runtime.snapshot(), filters = before.document().sheets[s].filters;
    const notify = vi.fn(), stop = runtime.subscribe(notify);
    let moved;
    try {moved = await commit(runtime, move); expect(notify).toHaveBeenCalledExactlyOnceWith(moved);} finally {stop();}
    const snapshot = runtime.snapshot();
    expect(snapshot.revision).toBe(before.revision + 1);
    for (const col of [5, 6, 7]) expect(snapshot.cell(s, {row: 1, col})).toBeUndefined();
    expect([5, 6, 7].map(col => snapshot.cell(s, {row: 3, col})?.input)).toEqual(["2", "5", "=F4*G4"]);
    expect(snapshot.cell(s, {row: 3, col: 7})?.value).toEqual({kind: "number", value: 10});
    expect(Array.from({length: 6}, (_, row) => snapshot.cell(s, {row, col: 9})?.input))
      .toEqual(["=SUM(H3:H5)", "=SUBTOTAL(9,H3:H5)", "=H4", "=#REF!", "=SUM(F4:H4)", "=SUM(#REF!)"]);
    expect(snapshot.cell(s, {row: 0, col: 9})?.value).toEqual({kind: "number", value: 70});
    expect(snapshot.cell(s, {row: 1, col: 9})?.value).toEqual({kind: "number", value: criteria === "none" ? 70 : criteria === "label" ? 10 : 60});
    expect(snapshot.sheet(s).filteredRows).toEqual(criteria === "none" ? {} : criteria === "label" ? {2: true, 4: true} : {1: true, 3: true});
    expect(snapshot.document().sheets[s].filters).toEqual(filters);
    expect(snapshot.cell("sheet-2", {row: 0, col: 0})).toMatchObject({input: "=SUM(Orders!$H$3:$H$5)", value: {kind: "number", value: 70}});
    expect(snapshot.cell("sheet-2", {row: 1, col: 0})).toMatchObject({input: "=Orders!H4", value: {kind: "number", value: 10}});
    expect(snapshot.cell("sheet-2", {row: 2, col: 0})?.input).toBe("=#REF!");
    expect((await runtime.restore(moved.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().sheet(s).filteredRows).toEqual(before.sheet(s).filteredRows);
    expect((await runtime.restore(moved.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(snapshot.document());
    expect(runtime.snapshot().sheet(s).filteredRows).toEqual(snapshot.sheet(s).filteredRows);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(snapshot.document())), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(snapshot.document());
      expect(loaded.runtime.snapshot().sheet(s).filteredRows).toEqual(snapshot.sheet(s).filteredRows);
      await commit(loaded.runtime, {kind: "cells.write", sheetId: s, writes: [{row: 3, col: 5, input: "6"}]});
      expect(loaded.runtime.snapshot().cell(s, {row: 0, col: 9})?.value).toEqual({kind: "number", value: 90});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("moves metadata and validation while replaying retained rules and formula names", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "cells.format", sheetId: s, writes: [{row: 1, col: 5, format: {bold: true, displayFormat: "0.00"}}]});
    await commit(runtime, {kind: "cells.annotate", sheetId: s, writes: [{row: 1, col: 5, note: {author: "Ada", text: "Move me"},
      hyperlink: {kind: "range", sheetId: s, range: range(1, 7)}}]});
    await commit(runtime, {kind: "cells.annotate", sheetId: "sheet-2", writes: [{row: 3, col: 0, hyperlink: {kind: "range", sheetId: s, range: range(1, 5, 1, 7)}}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId: s, definition: {ranges: [range(1, 5)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "literal", value: 0}}}});
    await commit(runtime, {kind: "dataValidation.create", sheetId: s, definition: {ranges: [range(8, 9)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "customFormula", formula: "=SUM($H$2:$H$5)=70", formulaAnchor: {row: 8, col: 9}}}});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: s, definition: {ranges: [range(7, 9)], condition: {type: "formula", formula: "=SUM($H$2:$H$5)=70"}, format: {italic: true}}});
    await commit(runtime, {kind: "name.setFormula", name: "Summary", sheetId: s, baseCell: {row: 0, col: 0}, refersTo: "=SUM(Orders!$H$2:$H$5)"});
    await commit(runtime, {kind: "cells.write", sheetId: s, writes: [{row: 7, col: 9, input: "=Summary"}]});
    await commit(runtime, move);
    expect(runtime.snapshot().cell(s, {row: 3, col: 5})).toMatchObject({format: {bold: true, displayFormat: "0.00"}, note: {author: "Ada", text: "Move me"}, hyperlink: {kind: "range", sheetId: s, range: range(3, 7)}});
    expect(runtime.snapshot().cell("sheet-2", {row: 3, col: 0})?.hyperlink).toEqual({kind: "range", sheetId: s, range: range(3, 5, 3, 7)});
    expect(runtime.snapshot().sheet(s).dataValidationRules).toHaveLength(2);
    expect(runtime.snapshot().sheet(s).dataValidationRules?.[0].ranges).toEqual([range(3, 5)]);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(s, {row: 7, col: 9})?.value).toEqual({kind: "number", value: 70});
      expect(loaded.runtime.snapshot().format(s, {row: 7, col: 9}).format?.italic).toBe(true);
      await commit(loaded.runtime, {kind: "cells.write", sheetId: s, writes: [{row: 8, col: 9, input: "valid"}]});
      const before = loaded.runtime.snapshot();
      expect(await loaded.runtime.execute({kind: "cells.write", sheetId: s, writes: [{row: 3, col: 5, input: "-1"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(loaded.runtime.snapshot()).toBe(before);
      await commit(loaded.runtime, {kind: "cells.write", sheetId: s, writes: [{row: 3, col: 5, input: "6"}]});
      expect(loaded.runtime.snapshot().cell(s, {row: 7, col: 9})?.value).toEqual({kind: "number", value: 90});
      expect(loaded.runtime.snapshot().format(s, {row: 7, col: 9}).format?.italic ?? false).toBe(false);
      expect(await loaded.runtime.execute({kind: "cells.write", sheetId: s, writes: [{row: 8, col: 9, input: "invalid"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it.each(["interior", "outside", "overlap", "filter-header", "filter-boundary", "direct-source", "direct-target", "link-target"])("rejects %s with exact rollback", async boundary => {
  const runtime = await fixture();
  try {
    let command = move;
    if (boundary === "interior") await commit(runtime, {kind: "cells.write", sheetId: s, writes: [{row: 8, col: 9, input: "=SUM(H1:H5)"}]});
    if (boundary === "outside") command = {...move, targetStart: {row: 7, col: 5}};
    if (boundary === "overlap") command = {...move, sourceRange: range(1, 5, 2, 7), targetStart: {row: 2, col: 5}};
    if (boundary.startsWith("filter-")) {
      await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: s}, range: range(0, 0, 4, 7), hasHeaders: true, criteria: {}});
      command = {...move, targetStart: boundary === "filter-header" ? {row: 0, col: 5} : {row: 4, col: 6}};
    }
    if (boundary.startsWith("direct-")) await commit(runtime, {kind: "name.setRange", name: "Direct", sheetId: s,
      start: {row: boundary === "direct-source" ? 1 : 3, col: 7}, end: {row: 4, col: 7}});
    if (boundary === "link-target") await commit(runtime, {kind: "cells.annotate", sheetId: "sheet-2", writes: [{row: 3, col: 0, hyperlink: {kind: "range", sheetId: s, range: range(3, 7)}}]});
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    try {
      expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "invalidRangeMove"});
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().document()).toEqual(before.document());
      expect(notify).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {runtime.dispose();}
});

// Results and formula spellings from the same Excel 16.114 probes as syntax tests.
it.each([
  ["A1", "A3", "=SUM(A1:A5)", "=SUM(A2:A5)", 120],
  ["A5", "A2", "=SUM(A1:A5)", "=SUM(A1:A4)", 130],
  ["A1", "C1", "=SUM(A1:D1)", "=SUM(B1:D1)", 16],
  ["C1", "A1", "=SUM(A1:C1)", "=SUM(A1:B1)", 5],
] as const)("evaluates the verified %s→%s edge move", async (from, to, input, formula, value) => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: s, writes: ["10", "20", "30", "40", "50"].map((input, row) => ({row, col: 0, input}))
      .concat([{row: 0, col: 1, input: "2"}, {row: 0, col: 2, input: "3"}, {row: 0, col: 3, input: "4"}, {row: 0, col: 5, input}])});
    await commit(runtime, {kind: "range.move", sourceSheetId: s, targetSheetId: s, sourceRange: {start: labelToCoord(from)!, end: labelToCoord(from)!}, targetStart: labelToCoord(to)!});
    expect(runtime.snapshot().cell(s, {row: 0, col: 5})).toMatchObject({input: formula, value: {kind: "number", value}});
  } finally {runtime.dispose();}
});
