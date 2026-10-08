import {expect, it, vi} from "vitest";
import {createBorderEdgeKey, getBorderContributionForOwner, getBorderEdgeOwnerForSide, getCellBorderEdgeRef} from "@msheet/core/borders";
import {extractFormulaRefs, getFormulaExpression} from "@msheet/formula-language";
import type {CellCoord} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", sides = ["top", "right", "bottom", "left"] as const;
const range = (start: CellCoord, end = start) => ({start, end});
const create = (rows: number, cols = rows) => createWorkbookRuntime({rows, cols}, () => {});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit;
}
const write = (coord: CellCoord, input: string, id = sheetId): WorkbookCommand => ({kind: "cells.write", sheetId: id, writes: [{...coord, input}]});
async function annotate(runtime: WorkbookRuntime, coord: CellCoord, label: string, hyperlink: import("../index").CellAnnotationWrite["hyperlink"]) {
  await commit(runtime, {kind: "cells.annotate", sheetId, writes: [{...coord, hyperlink, note: {author: "Ada", text: `${label} note`},
    commentThread: {persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: `${label} reviewer`}], comments: [{
      id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111",
      createdAt: "2026-08-21T10:00:00.000Z", text: `${label} comment`,
    }]}}]});
}
async function borders(runtime: WorkbookRuntime, coord: CellCoord, color: string) {
  const original: WorkbookCommand = {kind: "cells.borders", sheetId, writes: sides.map((side, index) => ({...coord, side,
    style: {color: `${color}${index}`, width: index + 1, lineStyle: index % 2 === 0 ? "solid" : "dashed"}}))};
  const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
  try {
    expect(await runtime.execute(original)).toMatchObject({status: "rejected", code: "invalidCellBorder"});
    expect(runtime.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
  } finally {stop();}
  // Original fixtures emitted five hex digits. Canonical document colors require
  // a valid color; preserve four distinct sides, widths, and alternating styles.
  await commit(runtime, {kind: "cells.borders", sheetId, writes: sides.map((side, index) => ({...coord, side,
    style: {color: `${color}0${index}`, width: index + 1, lineStyle: index % 2 === 0 ? "solid" : "dashed"}}))});
}
async function rich(runtime: WorkbookRuntime, coord: CellCoord, label: string) {
  await commit(runtime, write(coord, "42"));
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{...coord, format: {bold: true, bgColor: "#cceeff", displayFormat: "0.00"}}]});
  await annotate(runtime, coord, label, {kind: "external", target: `https://example.com/${label}`, tooltip: `${label} link`});
  await borders(runtime, coord, "#ab12");
  await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(coord)],
    condition: {kind: "list", source: {kind: "literal", values: ["42", "43"]}}, allowBlank: false, invalidBehavior: "warn"}});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(coord)],
    condition: {type: "cellValue", operator: "greaterThan", value: 40}, format: {italic: true, textColor: "#445566"}}});
}
function bundle(runtime: WorkbookRuntime, coord: CellCoord) {
  const snapshot = runtime.snapshot(), sheet = snapshot.sheet(sheetId), cell = snapshot.cell(sheetId, coord);
  const contains = (r: ReturnType<typeof range>) => coord.row >= r.start.row && coord.row <= r.end.row && coord.col >= r.start.col && coord.col <= r.end.col;
  const merge = Object.values(sheet.merges).find(contains), expression = getFormulaExpression(cell?.input ?? "");
  return {
    input: cell?.input ?? null,
    formulaReferences: expression === null ? [] : extractFormulaRefs(expression).map(ref => ({label: ref.label, sheet: ref.sheet ?? null, cells: ref.cells})),
    typedValue: cell?.value ?? null, source: cell?.source ?? null, format: cell?.format ?? null,
    borders: Object.fromEntries(sides.map(side => {
      const ref = getCellBorderEdgeRef(coord.row, coord.col, side);
      return [side, getBorderContributionForOwner(sheet.borderEdges[createBorderEdgeKey(ref.axis, ref.line, ref.offset)], getBorderEdgeOwnerForSide(side))?.style ?? null];
    })),
    dataValidation: (sheet.dataValidationRules ?? []).filter(rule => rule.ranges.some(contains)).map(({id: _id, ranges: _ranges, ...semantics}) => semantics),
    conditionalFormats: (sheet.conditionalFormats ?? []).filter(rule => rule.ranges.some(contains)).map(({id: _id, ranges: _ranges, ...semantics}) => semantics),
    hyperlink: cell?.hyperlink ?? null, note: cell?.note ?? null, commentThread: cell?.commentThread ?? null,
    merge: merge ? {isAnchor: merge.start.row === coord.row && merge.start.col === coord.col,
      startOffset: {row: merge.start.row - coord.row, col: merge.start.col - coord.col},
      endOffset: {row: merge.end.row - coord.row, col: merge.end.col - coord.col}} : null,
    spill: cell?.spill ?? null,
  };
}
async function history(runtime: WorkbookRuntime, result: Awaited<ReturnType<typeof commit>>) {
  expect((await runtime.restore(result.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(result.before.document());
  expect((await runtime.restore(result.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(result.after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(result.after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(result.after.document());} finally {loaded.runtime.dispose();}
}
const structuralCases = [
  {name: "inserts cells down", axis: "row", operation: "insert", mergeEnd: {row: 4, col: 3}, source: {row: 6, col: 3}, formulaDestination: {row: 7, col: 3}, expected: "=D7+Sheet2!B2", destination: {row: 4, col: 3}, at: {row: 2, col: 3}},
  {name: "deletes cells up", axis: "row", operation: "delete", mergeEnd: {row: 4, col: 3}, source: {row: 6, col: 3}, formulaDestination: {row: 5, col: 3}, expected: "=D5+Sheet2!B2", destination: {row: 2, col: 3}, at: {row: 2, col: 3}},
  {name: "inserts cells right", axis: "column", operation: "insert", mergeEnd: {row: 3, col: 4}, source: {row: 3, col: 6}, formulaDestination: {row: 3, col: 7}, expected: "=G4+Sheet2!B2", destination: {row: 3, col: 4}, at: {row: 3, col: 2}},
  {name: "deletes cells left", axis: "column", operation: "delete", mergeEnd: {row: 3, col: 4}, source: {row: 3, col: 6}, formulaDestination: {row: 3, col: 5}, expected: "=E4+Sheet2!B2", destination: {row: 3, col: 2}, at: {row: 3, col: 2}},
] as const;
it.each(structuralCases)("$name as one cell bundle", async test => {
  const runtime = create(12), source = {row: 3, col: 3};
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"}); await commit(runtime, write({row: 1, col: 1}, "8", "sheet-2"));
    await rich(runtime, source, test.name);
    await commit(runtime, {kind: "cells.merge", sheetId, range: range(source, test.mergeEnd), mode: "all", coveredContent: "reject"});
    await commit(runtime, write(test.source, test.axis === "row" ? "=D6+Sheet2!B2" : "=F4+Sheet2!B2"));
    const before = bundle(runtime, source), result = await commit(runtime, {kind: "range.shiftCells", sheetId, axis: test.axis, operation: test.operation, range: range(test.at)});
    expect(bundle(runtime, test.destination)).toEqual(before);
    expect(runtime.snapshot().cell(sheetId, test.formulaDestination)?.input).toBe(test.expected);
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it("rewrites cross-sheet formulas and range hyperlinks without moving the host bundle", async () => {
  const runtime = create(10, 8), coord = {row: 0, col: 0};
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"}); await commit(runtime, write({row: 1, col: 1}, "9", "sheet-2"));
    await commit(runtime, write(coord, "=Sheet2!B2"));
    await annotate(runtime, coord, "cross-sheet", {kind: "range", sheetId: "sheet-2", range: range({row: 1, col: 1})});
    const before = bundle(runtime, coord), result = await commit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: 0, count: 1});
    const after = bundle(runtime, coord);
    expect(after.input).toBe("=Sheet2!B3"); expect(after.formulaReferences).toEqual([{label: "Sheet2!B3", sheet: "Sheet2", cells: [{row: 2, col: 1}]}]);
    expect(after.hyperlink).toEqual({kind: "range", sheetId: "sheet-2", range: range({row: 2, col: 1})});
    expect({...after, input: null, formulaReferences: []}).toEqual({...before, input: null, formulaReferences: [], hyperlink: after.hyperlink});
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it.each(["partial merge overlap", "complete bundle beyond the grid edge"])("rejects %s without tearing bundle semantics", async reason => {
  const partial = reason === "partial merge overlap", runtime = create(partial ? 8 : 5), coord = partial ? {row: 3, col: 3} : {row: 4, col: 2};
  try {
    await rich(runtime, coord, partial ? "partial-merge" : "edge");
    if (partial) await commit(runtime, {kind: "cells.merge", sheetId, range: range(coord, {row: 3, col: 4}), mode: "all", coveredContent: "reject"});
    const before = runtime.snapshot(), original = bundle(runtime, coord), notify = vi.fn(), stop = runtime.subscribe(notify);
    const query = {sheetId, axis: "row" as const, operation: "insert" as const, range: range(partial ? {row: 2, col: 3} : coord)};
    try {
      expect(await runtime.checkCellShift(query)).toMatchObject({status: "unavailable"});
      expect(await runtime.execute({kind: "range.shiftCells", ...query})).toMatchObject({status: "rejected"});
      expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
      expect(bundle(runtime, coord)).toEqual(original); expect(notify).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {runtime.dispose();}
});
const fills = [
  {direction: "down", source: {row: 1, col: 1}, destination: {row: 2, col: 1}, range: range({row: 1, col: 1}, {row: 2, col: 1}), expected: "=B3"},
  {direction: "up", source: {row: 2, col: 1}, destination: {row: 1, col: 1}, range: range({row: 1, col: 1}, {row: 2, col: 1}), expected: "=B2"},
  {direction: "right", source: {row: 1, col: 1}, destination: {row: 1, col: 2}, range: range({row: 1, col: 1}, {row: 1, col: 2}), expected: "=C2"},
  {direction: "left", source: {row: 1, col: 2}, destination: {row: 1, col: 1}, range: range({row: 1, col: 1}, {row: 1, col: 2}), expected: "=B2"},
] as const;
it.each(fills)("copy-fill $direction clones cell content, format, border, validation, and annotations", async test => {
  const runtime = create(8);
  try {
    await commit(runtime, write(test.source, `=${String.fromCharCode(65 + test.source.col)}${test.source.row + 1}`));
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{...test.source, format: {bold: true, bgColor: "#ddeeff"}}]});
    await borders(runtime, test.source, "#cd34");
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(test.source)], allowBlank: true, invalidBehavior: "warn", condition: {kind: "list", source: {kind: "literal", values: ["0"]}}}});
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await annotate(runtime, test.source, test.direction, {kind: "range", sheetId: "sheet-2", range: range({row: 4, col: 4}, {row: 5, col: 5})});
    await commit(runtime, write(test.destination, "stale")); await annotate(runtime, test.destination, "stale", {kind: "external", target: "https://example.com/stale"});
    const source = bundle(runtime, test.source), result = await commit(runtime, {kind: "range.fill", sheetId, range: test.range, options: {kind: "copy", direction: test.direction}});
    const target = bundle(runtime, test.destination);
    expect(target.input).toBe(test.expected);
    for (const key of ["format", "borders", "dataValidation", "hyperlink", "note"] as const) expect(target[key], key).toEqual(source[key]);
    // The stale destination shares a person ID with different semantics. Both
    // its copied person and comment receive distinct deterministic identities.
    expect(target.commentThread).toEqual({persons: [{...source.commentThread!.persons[0], id: "00000000-0000-4000-8000-000000000001"}],
      comments: [{...source.commentThread!.comments[0], id: "00000000-0000-4000-8000-000000000002", personId: "00000000-0000-4000-8000-000000000001"}]});
    expect(bundle(runtime, test.source).commentThread).toEqual(source.commentThread);
    await history(runtime, result);
  } finally {runtime.dispose();}
});
it("cell-range snapshot history restores a cleared cell bundle exactly", async () => {
  const runtime = create(8), coord = {row: 2, col: 2};
  try {
    await rich(runtime, coord, "history");
    const before = bundle(runtime, coord), document = runtime.snapshot().document();
    const result = await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [range(coord)]});
    expect(result).toMatchObject({status: "committed", validation: [{sheetId, row: 2, col: 2, behavior: "warn"}]});
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    expect(runtime.snapshot().cell(sheetId, coord)?.input ?? "").toBe("");
    // Runtime history is a version token for the whole atomic operation, with no
    // separate mutable range-snapshot eligibility or restore method.
    await history(runtime, result.commit);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(bundle(runtime, coord)).toEqual(before); expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});
