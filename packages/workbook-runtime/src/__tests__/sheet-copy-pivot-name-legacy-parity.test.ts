import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
const sheet1Id = "sheet-1";
type Commit = (command: WorkbookCommand) => Promise<"committed" | "unchanged" | "rejected">;

it("maps copied Pivot-backed local names to the copied PivotTable", async () => {
  await scenario(async (runtime, commit) => {
    const dataSheetId = await addSheet(runtime, commit, "Sheet2");
    const data = [["Region", "Sales"], ["East", "10"], ["West", "20"]];
    for (const [row, values] of data.entries()) for (const [col, value] of values.entries()) {
      expect(await write(commit, dataSheetId, row, col, value)).toBe("committed");
    }
    const sourceId = "duplicate-name-pivot-source";
    const fieldIds = [`${sourceId}:field:1`, `${sourceId}:field:2`];
    // Source creation and Pivot creation are one atomic runtime command;
    // source identity is allocated, while original field identities remain.
    expect(await commit({kind: "pivot.create", name: "PivotTable1", sheetId: sheet1Id,
      anchor: {row: 5, col: 0}, source: {kind: "range", sheetId: dataSheetId,
        range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds, refreshPolicy: "manual"},
      definition: {columnFieldIds: [], filters: [], measures: [{caption: "Sum of Sales", id: "sales-sum", sourceFieldId: fieldIds[1], summarizeBy: "sum"}], rowFieldIds: [fieldIds[0]]},
    })).toBe("committed");
    const created = Object.values(runtime.snapshot().document().pivotTables)[0];
    expect(created).toBeDefined();
    expect(runtime.snapshot().document().pivotSources[created.sourceId]).toMatchObject({id: created.sourceId, sheetId: dataSheetId, fieldIds});
    expect(await commit({kind: "name.setPivotResult", name: "PivotReport", pivotId: created.id, scope: {kind: "worksheet", sheetId: sheet1Id}})).toBe("committed");
    expect(await commit({kind: "sheet.duplicate", sheetId: sheet1Id, beforeSheetId: null})).toBe("committed");
    const doc = runtime.snapshot().document();
    const copiedSheetId = doc.sheetOrder.find(id => id !== sheet1Id && id !== dataSheetId)!;
    expect(copiedSheetId).toBeDefined();
    const copiedPivot = Object.values(doc.pivotTables).find(pivot => pivot.sheetId === copiedSheetId);
    expect(copiedPivot).toBeDefined();
    expect(Object.values(doc.namedRanges).find(name => name.name === "PivotReport" && name.scope?.kind === "worksheet" && name.scope.sheetId === copiedSheetId)).toMatchObject({source: {kind: "pivotTableResult", pivotTableId: copiedPivot?.id}, scope: {kind: "worksheet", sheetId: copiedSheetId}});
  });
});

it("rejects duplicate sheet names so refs stay unambiguous", async () => {
  await scenario(async (runtime, commit) => {
    expect(await write(commit, sheet1Id, 0, 0, "5")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate", sheetId: sheet1Id, start: {row: 0, col: 0}, scope: {kind: "worksheet", sheetId: sheet1Id}})).toBe("committed");
    const sheet2Id = await addSheet(runtime, commit, "Sheet2");
    expect(await write(commit, sheet2Id, 0, 0, "7")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate", sheetId: sheet2Id, start: {row: 0, col: 0}, scope: {kind: "worksheet", sheetId: sheet2Id}})).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 1, "=Sheet2!Rate")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(7);
    expect(await commit({kind: "sheet.rename", sheetId: sheet2Id, name: "sheet1"})).toBe("rejected");
    expect(runtime.snapshot().document().sheets[sheet2Id].name).toBe("Sheet2");
    expect(runtime.snapshot().document().sheets[sheet1Id].name).toBe("Sheet1");
    expect(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.input).toBe("=Sheet2!Rate");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(7);
  });
});

const write = (commit: Commit, sheetId: string, row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
async function addSheet(runtime: WorkbookRuntime, commit: Commit, name: string) {
  const before = runtime.snapshot().document().sheetOrder;
  expect(await commit({kind: "sheet.create", name})).toBe("committed");
  const added = runtime.snapshot().document().sheetOrder.filter(id => !before.includes(id));
  expect(added).toHaveLength(1);
  return added[0];
}
function unwrap(value: unknown) {
  return value && typeof value === "object" && "kind" in value && value.kind === "number" && "value" in value ? value.value : value;
}
async function scenario(run: (runtime: WorkbookRuntime, commit: Commit) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  async function commit(command: WorkbookCommand): ReturnType<Commit> {
    const before = runtime.snapshot();
    const result = await runtime.execute(command);
    if (result.status !== "committed") {
      expect(runtime.snapshot()).toBe(before);
      return result.status;
    }
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected cross-sheet reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (const sheetId of after.sheetOrder) {
        for (let row = 0; row < 10; row++) for (let col = 0; col < 4; col++) {
          expect(loaded.runtime.snapshot().cell(sheetId, {row, col})).toEqual(runtime.snapshot().cell(sheetId, {row, col}));
        }
      }
    } finally {loaded.runtime.dispose();}
    return result.status;
  }
  try {await run(runtime, commit);} finally {runtime.dispose();}
}
