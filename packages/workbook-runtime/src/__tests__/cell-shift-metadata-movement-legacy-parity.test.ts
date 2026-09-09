import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookSnapshot} from "../index";
const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
it("moves formatting, borders, validation, conditional formats, merges, tables, and names", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  let persisted: unknown;
  const save = vi.fn(() => {persisted = JSON.parse(JSON.stringify(runtime.snapshot().document()));});
  runtime.subscribe(save);
  try {
    await commit(runtime, {kind: "cells.edit", sheetId, row: 1, col: 0, input: "Styled"});
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bold: true, bgColor: "#fee2e2"}}]});
    await commit(runtime, {kind: "cells.borders", sheetId, writes: [{row: 1, col: 0, side: "bottom", style: {color: "#dc2626", width: 2, lineStyle: "solid"}}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(1, 0, 1, 1)],
      condition: {kind: "list", source: {kind: "literal", values: ["Styled", "Other"]}}, allowBlank: true, invalidBehavior: "reject"}});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(1, 0, 1, 1)],
      condition: {type: "text", operator: "contains", value: "Style"}, format: {textColor: "#dc2626"}}});
    await commit(runtime, {kind: "name.setRange", sheetId, name: "Shifted", ...range(1, 0, 1, 1)});
    for (const [row, col, input] of [[3, 0, "Name"], [3, 1, "Value"], [4, 0, "Tea"], [4, 1, "2"]] as const)
      await commit(runtime, {kind: "cells.edit", sheetId, row, col, input});
    await commit(runtime, {kind: "table.create", sheetId, start: {row: 3, col: 0}, end: {row: 5, col: 1}, hasHeaders: true});
    await commit(runtime, {kind: "cells.merge", sheetId, range: range(7, 0, 7, 1), mode: "all", coveredContent: "reject"});
    await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: range(0, 0, 0, 1)});
    const verify = (snapshot: WorkbookSnapshot) => {
      expect(snapshot.cell(sheetId, {row: 2, col: 0})?.format).toEqual({bold: true, bgColor: "#fee2e2"});
      expect(snapshot.sheet(sheetId).borderEdges["h:3:0"]).toBeDefined();
      expect(snapshot.dataValidation(sheetId, {row: 2, col: 0})?.rule).toBeDefined();
      expect(snapshot.sheet(sheetId).conditionalFormats?.[0].ranges).toEqual([range(2, 0, 2, 1)]);
      expect(Object.values(snapshot.namedRanges).find(name => name.name === "Shifted")).toMatchObject(range(2, 0, 2, 1));
      expect(snapshot.tables["table-1"].range).toEqual(range(4, 0, 6, 1));
      expect(Object.values(snapshot.sheet(sheetId).merges)).toContainEqual(range(8, 0, 8, 1));
    };
    verify(runtime.snapshot());
    expect(save).toHaveBeenCalled();
    expect(persisted).toEqual(runtime.snapshot().document());
    const loaded = loadWorkbookRuntime(persisted, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {verify(loaded.runtime.snapshot());} finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("rewrites chart, filter, and formula-bearing rule references", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    for (const [row, col, input] of [[0, 0, "Status"], [1, 0, "Keep"], [2, 0, "Drop"], [0, 1, "Amount"], [1, 1, "10"], [2, 1, "20"]] as const)
      await commit(runtime, {kind: "cells.edit", sheetId, row, col, input});
    await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId}, range: range(0, 0, 2, 1), hasHeaders: true,
      criteria: {0: {type: "equals", value: "Keep"}}});
    await commit(runtime, {kind: "chart.create", definition: {sheetId: "sheet-2", name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {source: {kind: "range", orientation: "columns", sheetId, range: range(0, 0, 2, 1)}}}});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(0, 3)],
      condition: {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=A2"}}, format: {bold: true}}});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 4)],
      condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "formula", formula: "=A2"}},
      allowBlank: true, invalidBehavior: "reject"}});
    await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: range(0, 0, 0, 1)});
    const after = runtime.snapshot();
    expect(Object.values(after.sheet(sheetId).filters).map(filter => filter.range)).toEqual([range(1, 0, 3, 1)]);
    expect(after.document().sheetObjects["object-1"].chart?.source).toMatchObject({range: range(1, 0, 3, 1)});
    expect(after.sheet(sheetId).conditionalFormats?.[0].condition).toEqual({type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=A3"}});
    expect(after.sheet(sheetId).dataValidationRules?.[0].condition).toMatchObject({kind: "number", operand: {kind: "formula", formula: "=A3"}});
  } finally {runtime.dispose();}
});
