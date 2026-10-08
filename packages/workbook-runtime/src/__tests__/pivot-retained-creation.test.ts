import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", sourceId = "pivot-source-1";
const definition = {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  const commit = async (command: WorkbookCommand) => {const outcome = await runtime.execute(command); expect(outcome.status).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;};
  await commit({kind: "cells.write", sheetId, writes: [["Region", "Amount"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  const create = (name: string, row: number): Extract<WorkbookCommand, {kind: "pivot.create"}> => ({kind: "pivot.create", name, sheetId, anchor: {row, col: 0}, definition, source: {kind: "existing", sourceId}});
  await commit({...create("First", 5), source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "amount"]}});
  return {runtime, commit, create};
}
it("uses the latest retained revision when manual siblings have different captures", async () => {
  const {runtime, commit, create} = await fixture();
  try {
    await commit(create("Second", 10));
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]});
    await commit({kind: "pivot.refresh", pivotIds: ["pivot-2"]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "25"}]});
    const before = runtime.snapshot(), outcome = await commit(create("Third", 15)), after = runtime.snapshot();
    expect(after.pivotEditor("pivot-1")?.retained?.sourceRevision).toBe(1);
    expect(after.pivotEditor("pivot-2")?.retained?.sourceRevision).toBe(2);
    expect(after.pivotEditor("pivot-3")?.retained).toMatchObject({sourceRevision: 2, resultRevision: 1, sourceChanged: true});
    expect(after.cell(sheetId, {row: 18, col: 1})?.value).toEqual({kind: "number", value: 35});
    expect((await runtime.restore(outcome.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(outcome.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
it("rejects a newly introduced live dependency cycle despite reusing a manual capture", async () => {
  const {runtime, commit, create} = await fixture();
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "=B14+1"}]});
    const before = runtime.snapshot();
    expect(await runtime.execute(create("Cycle", 10))).toMatchObject({status: "rejected", code: "pivotDependencyCycle"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 1});
    await commit({...create("Safe", 10), anchor: {row: 10, col: 3}});
    expect(Object.keys(runtime.snapshot().document().pivotTables)).toEqual(["pivot-1", "pivot-2"]);
    expect(runtime.snapshot().cell(sheetId, {row: 13, col: 4})?.value).toEqual({kind: "number", value: 30});
  } finally {runtime.dispose();}
});
