import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime} from "../index";
import type {WorkbookCommand} from "../commands";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {strictReload} from "./helpers/strict-reload";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const sheetId = "sheet-1", edge = {row: 1048575, col: 16383};
const point = (row: number, col: number) => ({start: {row, col}, end: {row, col}});
const onError = (error: unknown) => {throw error;};

it("accepts the last cell, preserves exact history and rejects even empty or null writes outside either axis", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 2, cols: 2}, onError);
  try {
    const retained = runtime.snapshot(), before = retained.document();
    const edit = await runtime.execute({kind: "cells.write", sheetId, writes: [{...edge, input: "17"}]});
    expect(edit.status).toBe("committed"); if (edit.status !== "committed") throw Error("Expected edge write");
    expect(runtime.snapshot().cell(sheetId, edge)?.value).toEqual({kind: "number", value: 17});
    expect(runtime.snapshot().sheets[0]).toMatchObject({rows: 1048576, columns: 16384});
    const after = runtime.snapshot().document();
    expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(edit.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
    expect(retained.document()).toEqual(before);
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{...edge, format: {bold: true}}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, edge)?.format?.bold).toBe(true);
    for (const coord of [{row: 1048576, col: 0}, {row: 0, col: 16384}]) {
      const commands: WorkbookCommand[] = [
        {kind: "cells.write", sheetId, writes: [{...coord, input: ""}]},
        {kind: "cells.write", sheetId, writes: [{...coord, input: "3"}]},
        {kind: "cells.format", sheetId, writes: [{...coord, format: {bold: null}}]},
        {kind: "cells.borders", sheetId, writes: [{...coord, side: "bottom", style: {color: "#FF0000"}}]},
        {kind: "cells.borders", sheetId, writes: [{...coord, side: "right", style: null}]},
        {kind: "cells.annotate", sheetId, writes: [{...coord, note: null}]},
        {kind: "cells.formatRanges", sheetId, ranges: [point(coord.row, coord.col)], format: {bold: null}},
        {kind: "range.fill", sheetId, range: point(coord.row, coord.col), options: {kind: "copy", direction: "down"}},
        {kind: "range.copy", sourceSheetId: sheetId, sourceRange: point(0, 0), targetSheetId: sheetId, targetStart: coord},
      ];
      for (const command of commands) {
        const snapshot = runtime.snapshot();
        expect((await runtime.execute(command)).status, command.kind).toBe("rejected"); expect(runtime.snapshot()).toBe(snapshot);
      }
    }
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("validates default, loaded and requested dimensions before publication", async () => {
  for (const grid of [{rows: 1048577, cols: 1}, {rows: 1, cols: 16385}]) expect(() => new WorkbookRuntime({...options, ...grid}, onError)).toThrow();
  const runtime = new WorkbookRuntime({...options, rows: 2, cols: 2}, onError);
  try {
    for (const grid of [{rows: 1048577, cols: 2}, {rows: 2, cols: 16385}]) {
      const before = runtime.snapshot();
      for (const command of [{kind: "workbook.ensureGrid" as const, ...grid}, {kind: "sheet.ensureGrid" as const, sheetId, ...grid}]) {
        expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "invalidGridSize"}); expect(runtime.snapshot()).toBe(before);
      }
      for (const kind of ["default", "sheet"]) {
        const document = JSON.parse(JSON.stringify(before.document()));
        if (kind === "default") document.defaultGrid = grid;
        else {document.sheets[sheetId].gridRows = grid.rows; document.sheets[sheetId].gridCols = grid.cols;}
        expect(loadWorkbookRuntime(document, options, onError).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
      }
    }
    expect((await runtime.execute({kind: "workbook.ensureGrid", rows: 1048576, cols: 16384})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.create", name: "Edge"})).status).toBe("committed");
    expect(runtime.snapshot().sheets[1]).toMatchObject({rows: 1048576, columns: 16384});
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("returns REF before reading invalid reference geometry while preserving lazy branches and valid blank reads", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 12, cols: 3}, onError);
  const formulas = ["=A1048577+1", "=XFE1+1", "=SUM(A1048576:A1048577)", "=SUM(XFD1:XFE1)",
    "=ROWS(A1:A1048577)", "=COLUMNS(XFD1:XFE1)", "=INDEX(A1048576:A1048577,1)",
    '=INDIRECT("A1048577")', '=INDIRECT("XFE1")', '=OFFSET(A1,1048576,0)',
    '=IF(FALSE,A1048577,7)', '=IF(FALSE,SUM(XFD1:XFE1),7)', '=A1048576', '=XFD1'];
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: formulas.map((input, row) => ({row, col: 0, input}))})).status).toBe("committed");
    for (let row = 0; row < 10; row++) expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value, formulas[row]).toEqual({kind: "error", type: "#REF!"});
    for (const row of [10, 11]) expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toEqual({kind: "number", value: 7});
    for (const row of [12, 13]) expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toEqual({kind: "number", value: 0});
    expect(runtime.snapshot().sheets[0]).toMatchObject({rows: 14, columns: 3});
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("blocks arrays at global edges and rewrites copied references beyond either axis to REF", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 1048576, cols: 16384}, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 1048575, col: 0, input: "={1;2}"}, {row: 0, col: 16383, input: "={1,2}"},
      {row: 0, col: 0, input: "=A1048576"}, {row: 1, col: 0, input: "=XFD1"},
    ]})).status).toBe("committed");
    for (const coord of [{row: 1048575, col: 0}, {row: 0, col: 16383}]) expect(runtime.snapshot().cell(sheetId, coord)?.value).toEqual({kind: "error", type: "#SPILL!"});
    expect((await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, sourceRange: point(0, 0), targetSheetId: sheetId, targetStart: {row: 1, col: 0}})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("=#REF!");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "=XFD1"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, sourceRange: point(2, 0), targetSheetId: sheetId, targetStart: {row: 2, col: 1}})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.input).toBe("=#REF!");
    expect(runtime.snapshot().sheets[0]).toMatchObject({rows: 1048576, columns: 16384});
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("keeps high-key pending writes, deletions, no-ops and first-touch change order exact", () => {
  const base = new CellEditor<number>(null); base.set(262144, 0, 1); base.set(0, 0, 2);
  const cells = base.finish().cells, editor = new CellEditor(cells);
  editor.set(262144, 0, 3); editor.set(0, 0, 4); editor.delete(262144, 0); editor.set(262144, 0, 5);
  editor.set(1048575, 16383, 8); editor.delete(1048575, 16383);
  const result = editor.finish();
  expect(result.changes.map(({row, col}) => [row, col])).toEqual([[262144, 0], [0, 0]]);
  expect(readStoredCell(result.cells, 262144, 0)).toEqual({present: true, value: 5});
  expect(readStoredCell(cells, 262144, 0)).toEqual({present: true, value: 1});
});

it("rejects reference geometry shortcuts and blank skip-paste outside the global grid", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 4, cols: 2}, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 16383, input: "=7"},
      ...["=AREAS(XFE1)", "=AREAS(XFD1:XFE1)", "=FORMULATEXT(XFD1:XFE1)"].map((input, row) => ({row, col: 0, input})),
    ]})).status).toBe("committed");
    for (const row of [0, 1, 2]) expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toEqual({kind: "error", type: "#REF!"});
    const source = runtime.snapshot().captureRange(sheetId, point(3, 0)), before = runtime.snapshot();
    for (const coord of [{row: 1048576, col: 0}, {row: 0, col: 16384}]) {
      expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId,
        targetRange: point(coord.row, coord.col), options: {mode: "values", operation: "none", transpose: false, skipBlanks: true}})).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
    }
  } finally {runtime.dispose();}
});

it("keeps existing invalid references from blocking unrelated fixed-grid structural edits", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 8, cols: 4}, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "=IF(FALSE,XFE1,7)"}, {row: 0, col: 1, input: "=XFE1"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 1, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "error", type: "#REF!"});
    expect(before.cell(sheetId, {row: 0, col: 0})?.input).toBe("=IF(FALSE,XFE1,7)");
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("keeps invalid named-formula references broken when a relative caller would move them into the grid", async () => {
  const runtime = new WorkbookRuntime(options, onError);
  try {
    for (const [name, baseCell, refersTo] of [
      ["BeyondColumn", {row: 0, col: 1}, "=XFE1"], ["BeyondRow", {row: 2, col: 0}, "=A1048577"],
    ] as const) expect((await runtime.execute({kind: "name.setFormula", name, sheetId, baseCell, refersTo})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "=BeyondColumn"}, {row: 1, col: 0, input: "=BeyondRow"},
    ]})).status).toBe("committed");
    for (const row of [0, 1]) expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toEqual({kind: "error", type: "#REF!"});
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("rejects Pivot result growth past either global edge atomically", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 1048576, cols: 16384}, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [["Group", "Value"], ["A", "9"]]
      .flatMap((fields, row) => fields.map((input, col) => ({row, col, input})))})).status).toBe("committed");
    const source = {kind: "range" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["group", "value"]};
    const definition = {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "m", sourceFieldId: "value", caption: "Value", summarizeBy: "sum" as const}]};
    const before = runtime.snapshot();
    for (const anchor of [{row: 1048575, col: 3}, {row: 3, col: 16383}]) {
      expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor, source, definition})).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
    }
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});

it("retains fixed-axis obstruction policy at the last legal cell and one-past border edges", async () => {
  const runtime = new WorkbookRuntime({...options, rows: 1048576, cols: 16384}, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...edge, input: "8"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.borders", sheetId, writes: [
      {...edge, side: "bottom", style: {color: "#FF0000"}}, {...edge, side: "right", style: {color: "#FF0000"}},
    ]})).status).toBe("committed");
    const before = runtime.snapshot();
    for (const axis of ["row", "column"] as const) {
      expect((await runtime.execute({kind: "range.shiftCells", sheetId, axis, operation: "insert",
        range: axis === "row" ? point(0, edge.col) : point(edge.row, 0)})).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
    }
    for (const axis of ["row", "column"] as const) {
      expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation: "insert", index: 0, count: 1}))
        .toMatchObject({status: "rejected", code: "invalidStructuralEdit",
          message: "Inserting rows/columns would discard existing cells at the end of the sheet."});
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().cell(sheetId, edge)?.value).toEqual({kind: "number", value: 8});
    }
    const deleted = await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 1048575, count: 1});
    expect(deleted.status).toBe("committed"); if (deleted.status !== "committed") throw Error("Expected intentional deletion");
    expect(runtime.snapshot().cell(sheetId, edge)).toBeUndefined();
    expect(runtime.snapshot().sheets[0]).toMatchObject({rows: 1048576, columns: 16384});
    expect((await runtime.restore(deleted.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    strictReload(runtime, options);
  } finally {runtime.dispose();}
});
