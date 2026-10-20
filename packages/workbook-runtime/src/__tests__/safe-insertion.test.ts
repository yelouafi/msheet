import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

const id = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
}

it.each(["row", "column"] as const)("grows a sparse %s insertion past the authored last coordinate in one exact history entry", async axis => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await commit(runtime, {kind: "sheet.create", name: "Summary"});
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [
      {row: 99, col: 25, input: "7"}, {row: 0, col: 1, input: "=SUM(A1:A200)"},
      {row: 0, col: 2, input: "=A150"}, {row: 1, col: 1, input: "=SUM(A1:AZ1)"},
    ]});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=Sheet1!Z100"}]});
    await commit(runtime, {kind: "name.setRange", name: "Tail", sheetId: id, start: {row: 99, col: 25}, end: {row: 99, col: 25}});
    const before = runtime.snapshot().document();
    const inserted = await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 4, count: 1});
    const after = runtime.snapshot().document();
    expect(after.sheets[id]).toMatchObject({gridRows: axis === "row" ? 101 : 100, gridCols: axis === "column" ? 27 : 26});
    expect(after.defaultGrid).toEqual(axis === "row" ? {rows: 101, cols: 26} : {rows: 100, cols: 27});
    expect(after.sheets[id].cells).toHaveLength(4);
    expect(Object.values(after.namedRanges)).toHaveLength(1);
    expect(Object.values(after.namedRanges)[0]).toMatchObject(axis === "row"
      ? {start: {row: 100, col: 25}, end: {row: 100, col: 25}}
      : {start: {row: 99, col: 26}, end: {row: 99, col: 26}});
    expect(runtime.snapshot().cell(id, axis === "row" ? {row: 100, col: 25} : {row: 99, col: 26})?.input).toBe("7");
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})).toMatchObject({input: axis === "row" ? "=Sheet1!Z101" : "=Sheet1!AA100", value: {kind: "number", value: 7}});
    expect(runtime.snapshot().cell(id, {row: 0, col: 1})?.input).toBe(axis === "row" ? "=SUM(A1:A201)" : "=SUM(A1:A200)");
    expect(runtime.snapshot().cell(id, {row: 0, col: 2})?.input).toBe(axis === "row" ? "=A151" : "=A150");
    expect(runtime.snapshot().cell(id, {row: 1, col: 1})?.input).toBe(axis === "column" ? "=SUM(A1:BA1)" : "=SUM(A1:AZ1)");
    await runtime.restore(inserted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(inserted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(after, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      await commit(loaded.runtime, {kind: "sheet.ensureGrid", sheetId: id, rows: 201, cols: 53});
      await commit(loaded.runtime, {kind: "cells.write", sheetId: id, writes: [axis === "row" ? {row: 150, col: 0, input: "11"} : {row: 0, col: 52, input: "11"}]});
      expect(loaded.runtime.snapshot().cell(id, axis === "row" ? {row: 0, col: 1} : {row: 1, col: 1})?.value).toEqual({kind: "number", value: 11});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("commits safe partially capped %s growth with exact history", async axis => {
  const runtime = createWorkbookRuntime({rows: axis === "row" ? 1048575 : 4, cols: axis === "column" ? 16383 : 4}, () => {});
  try {
    const source = axis === "row" ? {row: 1048573, col: 0} : {row: 0, col: 16381};
    const destination = axis === "row" ? {row: 1048575, col: 0} : {row: 0, col: 16383};
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...source, input: "safe tail"}]});
    const before = runtime.snapshot().document();
    const inserted = await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 1, count: 2});
    const after = runtime.snapshot().document();
    expect(after.sheets[id]).toMatchObject(axis === "row" ? {gridRows: 1048576, gridCols: 4} : {gridRows: 4, gridCols: 16384});
    expect(after.sheets[id].cells).toHaveLength(1);
    expect(runtime.snapshot().cell(id, destination)?.input).toBe("safe tail");
    expect(runtime.snapshot().cell(id, source)).toBeUndefined();
    await runtime.restore(inserted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(inserted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("extends near-tail %s formatting across the old extent without allocating cells", async axis => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 100}, () => {});
  try {
    const range = {start: {row: 0, col: 0}, end: axis === "row" ? {row: 99, col: 0} : {row: 0, col: 99}};
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: id, definition: {
      ranges: [range], condition: {type: "formula", formula: "=A1>0"}, format: {bold: true},
    }});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 97, count: 5});
    const sheet = runtime.snapshot().document().sheets[id];
    expect(sheet).toMatchObject(axis === "row" ? {gridRows: 105, gridCols: 100} : {gridRows: 100, gridCols: 105});
    expect(sheet.cells).toEqual([]);
    expect(sheet.conditionalFormats).toHaveLength(1);
    expect(sheet.conditionalFormats![0].ranges).toEqual([{start: {row: 0, col: 0},
      end: axis === "row" ? {row: 104, col: 0} : {row: 0, col: 104}}]);
  } finally {runtime.dispose();}
});

it("grows even a blank tail without allocating cells", async () => {
  const runtime = createWorkbookRuntime({rows: 1000, cols: 26}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 482, col: 0, input: "Footer"}]});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 2, count: 2});
    expect(runtime.snapshot().sheet(id)).toMatchObject({rows: 1002, columns: 26});
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
    expect(runtime.snapshot().cell(id, {row: 484, col: 0})?.input).toBe("Footer");
    expect(runtime.snapshot().document().sheets[id].rowHeights).toEqual({});
    await commit(runtime, {kind: "sheet.create", name: "Later"});
    expect(runtime.snapshot().sheet("sheet-2")).toMatchObject({rows: 1002, columns: 26});
    expect(runtime.snapshot().document().sheets["sheet-2"].cells).toEqual([]);
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("caps %s growth at the hard bound and rejects authored overflow atomically", async axis => {
  const max = axis === "row" ? 1048576 : 16384;
  const point = (n: number) => axis === "row" ? {row: n, col: 0} : {row: 0, col: n};
  const runtime = createWorkbookRuntime({rows: axis === "row" ? max - 1 : 4, cols: axis === "column" ? max - 1 : 4}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...point(max - 2), input: "tail"}]});
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 1, count: 2}))
      .toMatchObject({status: "rejected", code: "invalidStructuralEdit", message: "Inserting rows/columns would discard existing cells at the end of the sheet."});
    expect(runtime.snapshot()).toBe(before);
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 1, count: 1});
    expect(runtime.snapshot().sheet(id)[axis === "row" ? "rows" : "columns"]).toBe(max);
    expect(runtime.snapshot().cell(id, point(max - 1))?.input).toBe("tail");
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
    const capped = runtime.snapshot();
    expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 1, count: 1})).toMatchObject({status: "rejected", code: "invalidStructuralEdit"});
    expect(runtime.snapshot()).toBe(capped);
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("commits a safe blank-tail %s insertion at MAX and clips full-axis metadata", async axis => {
  const runtime = createWorkbookRuntime({rows: axis === "row" ? 1048576 : 4, cols: axis === "column" ? 16384 : 4}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 1, col: 0, input: "kept"}]});
    if (axis === "row") {
      await commit(runtime, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 1, col: 3}, end: {row: 1048575, col: 3}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "warn"}});
      await commit(runtime, {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [{start: {row: 1, col: 3}, end: {row: 1048575, col: 3}}], condition: {type: "formula", formula: "=TRUE"}, format: {bold: true}}});
    } else await commit(runtime, {kind: "sheet.setAxisRangeVisibility", sheetId: id, axis, ranges: [{start: 26, end: 16383}], hidden: true});
    const before = runtime.snapshot();
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 2, count: 1});
    const after = runtime.snapshot();
    expect(after).not.toBe(before);
    expect(after.sheet(id)).toMatchObject({rows: axis === "row" ? 1048576 : 4, columns: axis === "column" ? 16384 : 4});
    expect(after.document().sheets[id].cells).toHaveLength(1);
    if (axis === "row") {
      expect(after.document().sheets[id].dataValidationRules).toHaveLength(1);
      expect(after.document().sheets[id].dataValidationRules![0].ranges).toEqual([{start: {row: 1, col: 3}, end: {row: 1048575, col: 3}}]);
      expect(after.document().sheets[id].conditionalFormats).toHaveLength(1);
      expect(after.document().sheets[id].conditionalFormats![0].ranges).toEqual([{start: {row: 1, col: 3}, end: {row: 1048575, col: 3}}]);
    } else {
      const hidden = after.document().sheets[id].hiddenColumns!;
      expect(Object.keys(hidden)).toHaveLength(16357);
      expect(hidden[26]).toBeUndefined(); expect(hidden[27]).toBe(true); expect(hidden[16383]).toBe(true);
    }
  } finally {runtime.dispose();}
});

it.each((["row", "column"] as const).flatMap(axis => (["format", "note", "hyperlink"] as const).map(metadata => ({axis, metadata}))))(
  "protects authored blank $metadata at the $axis hard bound", async ({axis, metadata}) => {
    const runtime = createWorkbookRuntime({rows: axis === "row" ? 1048576 : 4, cols: axis === "column" ? 16384 : 4}, () => {});
    try {
      const point = axis === "row" ? {row: 1048575, col: 0} : {row: 0, col: 16383};
      await commit(runtime, metadata === "format" ? {kind: "cells.format", sheetId: id, writes: [{...point, format: {bold: true}}]}
        : {kind: "cells.annotate", sheetId: id, writes: [{...point, ...(metadata === "note" ? {note: {author: "A", text: "Keep"}} : {hyperlink: {kind: "external", target: "https://example.com"}})}]});
      const before = runtime.snapshot();
      expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 0, count: 1})).toMatchObject({status: "rejected", code: "invalidStructuralEdit"});
      expect(runtime.snapshot()).toBe(before);
      expect(before.document().sheets[id].cells).toHaveLength(1);
    } finally {runtime.dispose();}
  });

it.each(["row", "column"] as const)("validates the original %s index including table append before growth", async axis => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    await commit(runtime, {kind: "table.create", sheetId: id, start: {row: 0, col: 0}, end: {row: 3, col: 3}});
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 4, count: 1})).toMatchObject({status: "rejected", code: "invalidStructuralEdit", message: "Invalid worksheet axis splice."});
    expect(runtime.snapshot()).toBe(before);
    expect(await runtime.execute({kind: axis === "row" ? "table.spliceRows" : "table.spliceColumns", tableId: "table-1", operation: "insert", index: axis === "row" ? 3 : 4, count: 1})).toMatchObject({status: "rejected", code: "invalidStructuralEdit", message: "Invalid worksheet axis splice."});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("extends historical named %s caller bindings before splice and replays newly inserted callers after reload", async axis => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {}), point = (n: number) => axis === "row" ? {row: n, col: 0} : {row: 0, col: n};
  try {
    await commit(runtime, {kind: "sheet.create", name: "Data"});
    await commit(runtime, {kind: "sheet.ensureGrid", sheetId: "sheet-2", rows: 10, cols: 10});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{...point(4), input: "50"}, {...point(5), input: "60"}]});
    await commit(runtime, {kind: "name.setFormula", name: "Relative", sheetId: "sheet-2", scope: {kind: "worksheet", sheetId: "sheet-2"}, baseCell: {row: 0, col: 0}, refersTo: axis === "row" ? "=$A1" : "=A$1"});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis, operation: "delete", index: 0, count: 1});
    const inserted = await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis, operation: "insert", index: 3, count: 2});
    const grown = runtime.snapshot().document();
    expect(grown.sheets[id]).toMatchObject(axis === "row" ? {gridRows: 6, gridCols: 4} : {gridRows: 4, gridCols: 6});
    expect(Object.values(grown.namedRanges)).toHaveLength(1);
    expect(Object.values(grown.namedRanges)[0].refersTo).toBe(axis === "row" ? "=$A1" : "=A$1");
    await runtime.restore(inserted.commit.history, "undo"); expect(runtime.snapshot().sheet(id)).toMatchObject({rows: 4, columns: 4});
    await runtime.restore(inserted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(grown);
    const loaded = loadWorkbookRuntime(grown, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      await commit(loaded.runtime, {kind: "cells.write", sheetId: id, writes: [3, 4].map(n => ({...point(n), input: "=Data!Relative"}))});
      expect(loaded.runtime.snapshot().cell(id, point(3))?.value).toEqual({kind: "number", value: 50});
      expect(loaded.runtime.snapshot().cell(id, point(4))?.value).toEqual({kind: "number", value: 60});
      await commit(loaded.runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{...point(5), input: "66"}]});
      expect(loaded.runtime.snapshot().cell(id, point(4))?.value).toEqual({kind: "number", value: 66});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
