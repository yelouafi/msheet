import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
  ]});
  await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  return runtime;
}
it.each([false, true])("renames headers against all final pasted formulas regardless of region order (reverse=%s)", async reverse => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 4, input: "Thing"}, {row: 2, col: 4, input: '=\"Item\"&Sales[[#Headers],[Item]]'},
    ]});
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 4}, end: {row: 2, col: 4}}],
      condition: {type: "formula", formula: '=Sales[[#Headers],[Item]]="Thing"'}, format: {italic: true},
    }})).status).toBe("committed");
    const sources = (reverse ? [2, 0] : [0, 2]).map(row => runtime.snapshot().captureRange(sheetId, {start: {row, col: 4}, end: {row, col: 4}}));
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    const result = await runtime.execute({kind: "range.pasteRegions", sources, targetSheetId: sheetId, targetStart: {row: 0, col: 0}});
    expect(result.status).toBe("committed"); expect(publications).toBe(1);
    expect(runtime.snapshot().tables[tableId].columns[0].name).toBe("Thing");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.input).toBe('="Item"&Sales[[#Headers],[Thing]]');
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.value).toBe("ItemThing");
    const rules = runtime.snapshot().document().sheets[sheetId].conditionalFormats!;
    expect(rules).toHaveLength(2); expect(rules[1].formulaBindings?.[0].bindings).toHaveLength(2);
    expect(runtime.snapshot().format(sheetId, {row: 2, col: 0}).format?.italic).toBe(true);
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("swaps separately captured header labels without creating a transient duplicate suffix", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 4, input: "Derived"}, {row: 0, col: 5, input: "Item"}, {row: 6, col: 0, input: "=Sales[[#Headers],[Item]]"},
    ]});
    const sources = [4, 5].map(col => runtime.snapshot().captureRange(sheetId, {start: {row: 0, col}, end: {row: 0, col}}));
    expect((await runtime.execute({kind: "range.pasteRegions", sources, targetSheetId: sheetId, targetStart: {row: 0, col: 0}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns.map(column => column.name)).toEqual(["Derived", "Item"]);
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 0})?.input).toBe("=Sales[[#Headers],[Derived]]");
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 0})?.value).toBe("Derived");
  } finally {runtime.dispose();}
});
