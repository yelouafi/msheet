import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";

async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed"); if (result.status !== "committed") throw Error("Expected commit");
  const after = runtime.snapshot();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}

it("bounds local and whole-axis edits to each worksheet even when another sheet is larger", async () => {
  const runtime = createWorkbookRuntime({rows: 2, cols: 2}, () => {});
  try {
    for (const name of ["Rows", "Columns"]) await commit(runtime, {kind: "sheet.create", name});
    await commit(runtime, {kind: "sheet.ensureGrid", sheetId: "sheet-1", rows: 5, cols: 5});
    expect(runtime.snapshot().sheet("sheet-1")).toMatchObject({rows: 5, columns: 5});
    for (const [sheetId, axis, edge, outside, label] of [
      ["sheet-2", "row", {row: 1, col: 0}, {row: 2, col: 0}, "row"],
      ["sheet-3", "column", {row: 0, col: 1}, {row: 0, col: 2}, "column"],
    ] as const) {
      expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 2, columns: 2});
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{...edge, input: `${label} edge`}]});
      const before = runtime.snapshot(), listener = vi.fn(), stop = runtime.subscribe(listener);
      try {
        for (const point of [outside, {row: 0, col: 0}]) {
          const query = {sheetId, axis, operation: "insert" as const, range: {start: point, end: point}};
          expect(await runtime.checkCellShift(query)).toMatchObject({status: "unavailable"});
          expect((await runtime.execute({kind: "range.shiftCells", ...query})).status).toBe("rejected");
          expect(runtime.snapshot()).toBe(before);
        }
        expect(listener).not.toHaveBeenCalled(); expect(before.cell(sheetId, edge)?.input).toBe(`${label} edge`);
      } finally {stop();}
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{...edge, input: `whole-${label} edge`}]});
      // Whole-axis insertion now grows the owning sheet, retaining its tail.
      await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis, operation: "insert", index: 0, count: 1});
      const moved = axis === "row" ? {row: 2, col: 0} : {row: 0, col: 2};
      expect(runtime.snapshot().cell(sheetId, moved)?.input).toBe(`whole-${label} edge`);
      expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
      await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis, operation: "delete", index: 0, count: 3});
      const after = runtime.snapshot();
      expect(after.sheet(sheetId)).toMatchObject(axis === "row" ? {rows: 3, columns: 2} : {rows: 2, columns: 3});
      expect(after.document().sheets[sheetId].cells).toEqual([]);
      for (const operation of ["insert", "delete"] as const) {
        expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation, index: 3, count: 1})).status).toBe("rejected");
        expect(runtime.snapshot()).toBe(after);
      }
    }
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("preserves historical named callers through complete %s deletion and growing insertion", async axis => {
  for (const operation of ["insert", "delete"] as const) {
    const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
    const point = (index: number) => axis === "row" ? {row: index, col: 0} : {row: 0, col: index};
    try {
      await commit(runtime, {kind: "sheet.create", name: "Data"});
      await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [0, 1, 2, 3].map(index => ({...point(index), input: `${(index + 1) * 10}`}))});
      await commit(runtime, {kind: "name.setFormula", name: "Relative", sheetId: "sheet-2",
        scope: {kind: "worksheet", sheetId: "sheet-2"}, baseCell: {row: 0, col: 0}, refersTo: axis === "row" ? "=$A1" : "=A$1"});
      // A surviving caller now refers to the second Data value. Replacing all
      // cells must not reconstruct this history from the current name label.
      await commit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis, operation: "delete", index: 0, count: 1});
      await commit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis, operation, index: 0, count: 6});
      await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [0, 1, 2].map(index => ({...point(index), input: "=Data!Relative"}))});
      if (operation === "insert") await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [6, 7, 8].map(index => ({...point(index), input: "=Data!Relative"}))});
      for (const [index, value] of [20, 30, 40].entries()) {
        expect(runtime.snapshot().cell("sheet-1", point(operation === "insert" ? index + 6 : index))?.value).toEqual({kind: "number", value});
        // Growth leaves surviving callers below the inserted band. Copying their
        // relative external reference back six places crosses the worksheet origin.
        if (operation === "insert") expect(runtime.snapshot().cell("sheet-1", point(index))?.value).toMatchObject({kind: "error", type: "#REF!"});
      }
      await commit(runtime, {kind: "sheet.rename", sheetId: "sheet-2", name: "Renamed"});
      await commit(runtime, {kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null});
      // This is a new caller of Data's existing local name, so its definition
      // supplies the initial history; the original caller retains its own.
      for (const index of [0, 1, 2]) {
        expect(runtime.snapshot().cell("sheet-3", point(index))?.value).toEqual({kind: "number", value: (index + 1) * 10});
        expect(runtime.snapshot().cell("sheet-1", point(operation === "insert" ? index + 6 : index))?.value).toEqual({kind: "number", value: [20, 30, 40][index]});
      }
      expect(runtime.snapshot().sheet("sheet-1")).toMatchObject(operation === "delete" ? {rows: 4, columns: 4} : axis === "row" ? {rows: 10, columns: 4} : {rows: 4, columns: 10});
    } finally {runtime.dispose();}
  }
});

it("grows table insertions and intentionally deletes columns without shrinking dimensions", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    await commit(runtime, {kind: "sheet.create", name: "Other"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
      ...["A", "B", "C", "D"].map((input, col) => ({row: 0, col, input})),
      ...[1, 2].flatMap(row => [0, 1, 2, 3].map(col => ({row, col, input: `${row * (col + 1)}`}))),
    ]});
    await commit(runtime, {kind: "table.create", sheetId: "sheet-1", name: "Edges", start: {row: 0, col: 0}, end: {row: 2, col: 3}});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=Edges[[#Headers],[C]]"}]});
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toBe("C");
    const before = runtime.snapshot(), columns = before.document().tables["table-1"].columns;
    for (const command of [
      {kind: "table.spliceRows" as const, tableId: "table-1", operation: "insert" as const, index: 1, count: 4},
      {kind: "table.spliceColumns" as const, tableId: "table-1", operation: "insert" as const, index: 1, count: 4},
    ]) {
      const inserted = await runtime.execute(command);
      expect(inserted.status).toBe("committed"); if (inserted.status !== "committed") throw Error(JSON.stringify(inserted));
      expect(runtime.snapshot().sheet("sheet-1")).toMatchObject(command.kind === "table.spliceRows" ? {rows: 8, columns: 4} : {rows: 4, columns: 8});
      await runtime.restore(inserted.commit.history, "undo");
      expect(runtime.snapshot().document()).toEqual(before.document());
    }
    const inserted = await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "insert", index: 1, count: 6});
    expect(inserted.status).toBe("committed"); if (inserted.status !== "committed") throw Error(JSON.stringify(inserted));
    expect(runtime.snapshot().sheet("sheet-1").columns).toBe(10);
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toBe("C");
    await runtime.restore(inserted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toBe("C");
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "delete", index: 1, count: 6});
    expect(runtime.snapshot().document().tables["table-1"]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, columns: [columns[0]]});
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#REF!"});
    expect(runtime.snapshot().sheet("sheet-1")).toMatchObject({rows: 4, columns: 4});
  } finally {runtime.dispose();}
});

it("grows an authored Pivot source and intentionally deletes unused fields while retaining the report", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 4}, () => {});
  try {
    await commit(runtime, {kind: "sheet.create", name: "Report"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
      ...["A", "B", "C", "D"].map((input, col) => ({row: 0, col, input})),
      ...[1, 2].flatMap(row => [0, 1, 2, 3].map(col => ({row, col, input: `${row * (col + 1)}`}))),
    ]});
    await commit(runtime, {kind: "pivot.create", name: "P", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 3}}, fieldIds: ["a", "b", "c", "d"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "a", caption: "Sum", summarizeBy: "sum"}]}});
    const retained = runtime.snapshot(), before = retained.document(), sourceId = before.pivotTables["pivot-1"].sourceId;
    const inserted = await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "insert", index: 1, count: 6});
    expect(inserted.status).toBe("committed"); if (inserted.status !== "committed") throw Error(JSON.stringify(inserted));
    expect(runtime.snapshot().sheet("sheet-1").columns).toBe(10);
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 2, col: 9}}});
    await runtime.restore(inserted.commit.history, "undo"); expect(runtime.snapshot().document()).toStrictEqual(before);
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "delete", index: 1, count: 6});
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({fieldIds: ["a"], range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}});
    expect(runtime.snapshot().document().pivotTables["pivot-1"]).toEqual(before.pivotTables["pivot-1"]);
    expect(runtime.snapshot().sheet("sheet-1")).toMatchObject({rows: 8, columns: 4});
  } finally {runtime.dispose();}
});
