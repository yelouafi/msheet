import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1";
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});
const splice = (axis: "row" | "column", operation: "insert" | "delete", index: number, count = 1): SingleWorkbookCommand =>
  ({kind: "sheet.spliceAxis", sheetId, axis, operation, index, count});
const write = (row: number, col: number, input: string): SingleWorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col, input}]});

it.each(["row", "column"] as const)("publishes %s edits once with formula relocation, reload, and exact history", async axis => {
  const runtime = create();
  await runtime.execute({kind: "workbook.batch", commands: [write(2, 2, "7"), write(5, 5, "=C3*2")]});
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  const result = await runtime.execute(splice(axis, "insert", 1, 2));
  expect(result.status).toBe("committed"); expect(publications).toBe(1);
  const after = runtime.snapshot(), formulaCell = axis === "row" ? {row: 7, col: 5} : {row: 5, col: 7};
  expect(after.cell(sheetId, formulaCell)?.value).toEqual({kind: "number", value: 14});
  const loaded = loadWorkbookRuntime(after.document(), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") expect(loaded.runtime.snapshot().cell(sheetId, formulaCell)?.value).toEqual({kind: "number", value: 14});
  if (result.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
});

it("validates earlier writes at structural destinations and rolls the whole batch back", async () => {
  const runtime = create();
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 2, col: 2}, end: {row: 2, col: 2}}],
    condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}});
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [write(2, 2, "bad"), splice("row", "insert", 1)]}))
    .toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 3, col: 2}]});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  expect((await runtime.execute({kind: "workbook.batch", commands: [write(2, 2, "bad"), splice("row", "insert", 1), write(3, 2, "TRUE")]})).status)
    .toBe("committed");
  expect(publications).toBe(1);
});

it("does not revalidate existing invalid data and retires deleted explicit inputs", async () => {
  const runtime = create();
  await runtime.execute(write(2, 2, "bad"));
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 2, col: 2}, end: {row: 4, col: 2}}],
    condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}});
  expect((await runtime.execute(splice("row", "insert", 1))).status).toBe("committed");
  expect((await runtime.execute({kind: "workbook.batch", commands: [write(3, 2, "bad"), splice("row", "delete", 3)]})).status).toBe("committed");
});

it("rejects invalid splices atomically and keeps the queue usable", async () => {
  const runtime = create(), before = runtime.snapshot();
  for (const command of [splice("row", "delete", 10, 1), splice("column", "insert", -1), splice("row", "insert", 0, 0),
    {...splice("row", "insert", 0), axis: "other"} as unknown as SingleWorkbookCommand]) {
    expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "invalidStructuralEdit"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute(splice("row", "delete", 0))).status).toBe("committed");
});

it("enforces structural source permissions through the public dispatcher", async () => {
  const runtime = create();
  expect((await runtime.execute({kind: "sheet.protect", sheetId, definition: {
    permissions: {...defaults, insertRows: true, deleteRows: true}, editableRanges: [
      {name: "Editable row", access: {kind: "open"}, ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 9}}]},
    ],
  }})).status).toBe("committed");
  const before = runtime.snapshot();
  expect(await runtime.execute(splice("column", "insert", 1))).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(await runtime.execute(splice("row", "delete", 1))).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(splice("row", "delete", 2))).status).toBe("committed");
  expect((await runtime.execute(splice("row", "insert", 1))).status).toBe("committed");
});

it.each(["row", "column"] as const)("rejects %s overflow with earlier batch writes, formulas and Pivot results intact", async axis => {
  const runtime = createWorkbookRuntime({rows: axis === "row" ? 1048576 : 10, cols: axis === "column" ? 16384 : 10}, () => {});
  try {
    expect((await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
        {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "10"},
        {row: 2, col: 0, input: "South"}, {row: 2, col: 1, input: "20"},
        {row: axis === "row" ? 1048575 : 9, col: axis === "column" ? 16383 : 9, input: "last-sale"},
      ]},
      {kind: "sheet.create", name: "Report"},
      {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 4, input: "=Sheet1!B2*2"}]},
      {kind: "pivot.create", name: "Sales Pivot", sheetId: "sheet-2", anchor: {row: 4, col: 0},
        source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
          fieldIds: ["region", "sales"], refreshPolicy: "onSourceChange"},
        definition: {rowFieldIds: [], columnFieldIds: [], filters: [],
          measures: [{id: "sum", sourceFieldId: "sales", caption: "Sum", summarizeBy: "sum"}]}},
    ]})).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document(), revision = before.revision;
    const serialized = JSON.stringify(document);
    expect(Object.keys(document.pivotSources)).toEqual(["pivot-source-1"]);
    expect(Object.keys(document.results.pivots)).toEqual(["pivot-1"]);
    expect(document.pivotSources["pivot-source-1"]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}});
    expect(document.results.pivots["pivot-1"].sourceSnapshot.records).toHaveLength(2);
    expect(document.results.pivots["pivot-1"].result.cells.filter(cell => cell.role === "grandTotal").map(cell => cell.value))
      .toEqual([{kind: "number", value: 30}]);
    expect(before.cell("sheet-2", {row: 0, col: 4})?.value).toEqual({kind: "number", value: 20});
    expect(await runtime.execute({kind: "workbook.batch", commands: [write(1, 1, "99"), write(5, 5, "transient"), splice(axis, "insert", 0)]}))
      .toMatchObject({status: "rejected", code: "invalidStructuralEdit",
        message: "Inserting rows/columns would discard existing cells at the end of the sheet."});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().revision).toBe(revision);
    expect(runtime.snapshot().document()).toStrictEqual(document);
    expect(runtime.snapshot().document().results).toStrictEqual(document.results);
    expect(JSON.stringify(runtime.snapshot().document())).toBe(serialized);
    expect(runtime.snapshot().cell(sheetId, {row: axis === "row" ? 1048575 : 9, col: axis === "column" ? 16383 : 9})?.input).toBe("last-sale");
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 5})).toBeUndefined();

    const deleted = await runtime.execute(splice(axis, "delete", axis === "row" ? 1048575 : 16383));
    expect(deleted.status).toBe("committed");
    if (deleted.status !== "committed") throw Error("Expected deletion");
    const cleared = runtime.snapshot().document();
    expect(runtime.snapshot().cell(sheetId, {row: axis === "row" ? 1048575 : 9, col: axis === "column" ? 16383 : 9})).toBeUndefined();
    await runtime.restore(deleted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(document);
    await runtime.restore(deleted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(cleared);
    const inserted = await runtime.execute(splice(axis, "insert", 0));
    expect(inserted.status).toBe("committed");
    if (inserted.status !== "committed") throw Error("Expected safe insertion");
    const after = runtime.snapshot().document();
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: axis === "row" ? 1048576 : 10, columns: axis === "column" ? 16384 : 10});
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 4})).toMatchObject({
      input: axis === "row" ? "=Sheet1!B3*2" : "=Sheet1!C2*2", value: {kind: "number", value: 20},
    });
    expect(after.results.pivots["pivot-1"].result.cells.filter(cell => cell.role === "grandTotal").map(cell => cell.value))
      .toEqual([{kind: "number", value: 30}]);
    await runtime.restore(inserted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(cleared);
    await runtime.restore(inserted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("rejects table %s insertion with expansion room when unrelated worksheet tail is occupied", async axis => {
  const runtime = createWorkbookRuntime({rows: axis === "row" ? 1048576 : 10, cols: axis === "column" ? 16384 : 10}, () => {}), tableId = "table-1";
  try {
    const tail = axis === "row" ? {row: 1048575, col: 7} : {row: 7, col: 16383};
    expect((await runtime.execute({kind: "table.create", sheetId, start: {row: 1, col: 1}, end: {row: 2, col: 2}})).status).toBe("committed");
    expect((await runtime.execute(write(tail.row, tail.col, "unrelated tail"))).status).toBe("committed");
    const before = runtime.snapshot();
    expect(Object.keys(before.tables)).toEqual([tableId]);
    expect(before.tables[tableId].range).toEqual({start: {row: 1, col: 1}, end: {row: 2, col: 2}});
    const command = {kind: axis === "row" ? "table.spliceRows" as const : "table.spliceColumns" as const,
      tableId, operation: "insert" as const, index: 1, count: 1};
    expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "invalidStructuralEdit",
      message: "Inserting rows/columns would discard existing cells at the end of the sheet."});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().cell(sheetId, tail)?.input).toBe("unrelated tail");
    expect((await runtime.execute(splice(axis, "delete", axis === "row" ? 1048575 : 16383))).status).toBe("committed");
    const cleared = runtime.snapshot().document(), inserted = await runtime.execute(command);
    expect(inserted.status).toBe("committed");
    if (inserted.status !== "committed") throw Error("Expected table insertion");
    const after = runtime.snapshot().document();
    expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 1, col: 1}, end: axis === "row" ? {row: 3, col: 2} : {row: 2, col: 3}});
    await runtime.restore(inserted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(cleared);
    await runtime.restore(inserted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
