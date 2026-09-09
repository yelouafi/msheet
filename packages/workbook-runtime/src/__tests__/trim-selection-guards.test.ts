import {expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
it("rejects oversized and invalid trim selections without changing an authored source cell", async () => {
  const runtime = createWorkbookRuntime({rows: 1001, cols: 101}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "  keep  "}]});
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    for (const range of [{start: {row: 0, col: 0}, end: {row: 1000, col: 100}}, {start: {row: -1, col: 0}, end: {row: 0, col: 0}}])
      expect(await runtime.execute({kind: "cells.trimWhitespace", sheetId, ranges: [range]})).toMatchObject({status: "rejected", code: "invalidTrimWhitespace"});
    stop(); expect(notify).not.toHaveBeenCalled(); expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("accepts exactly 100000 selected cells and counts overlapping coverage only once", async () => {
  const runtime = createWorkbookRuntime({rows: 1000, cols: 100}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 999, col: 99, input: "  boundary   value  "}]});
    const range = {start: {row: 0, col: 0}, end: {row: 999, col: 99}}, before = runtime.snapshot();
    const outcome = await runtime.execute({kind: "cells.trimWhitespace", sheetId, ranges: [range, range]});
    expect(outcome.status).toBe("committed"); expect(runtime.snapshot().cell(sheetId, {row: 999, col: 99})?.input).toBe("boundary value");
    if (outcome.status !== "committed") throw Error(JSON.stringify(outcome));
    const after = runtime.snapshot().document();
    await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("rejects a generated Pivot footprint before trimming another selected source cell", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["  North  ", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    const fields = ["trim-source:field:1", "trim-source:field:2"];
    expect((await runtime.execute({kind: "pivot.create", sheetId, name: "Trim protection", anchor: {row: 5, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: fields},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: fields[1], caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const before = runtime.snapshot(), range = before.pivotReports()[0].range!; expect(range).toBeDefined();
    const notify = vi.fn(), stop = runtime.subscribe(notify);
    expect(await runtime.execute({kind: "cells.trimWhitespace", sheetId, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}, range]})).toMatchObject({status: "rejected", code: "invalidTrimWhitespace"});
    stop(); expect(notify).not.toHaveBeenCalled(); expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("  North  ");
  } finally {runtime.dispose();}
});
