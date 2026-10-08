import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {normalizeChartSpec} from "@msheet/core/charts";
const sheet1Id = "sheet-1";
type Commit = (command: WorkbookCommand) => Promise<"committed" | "unchanged" | "rejected">;

it("duplicates a sheet with fresh durable ids and copy-following references", async () => {
  await scenario(async (runtime, commit) => {
    const doc = () => runtime.snapshot().document();
    expect(await commit({kind: "sheet.rename", sheetId: sheet1Id, name: "Data"})).toBe("committed");
    for (const [row, col, input] of [[0, 0, "Category"], [0, 1, "Amount"], [1, 0, "North"], [1, 1, "12"]] as const) {
      expect(await write(commit, sheet1Id, row, col, input)).toBe("committed");
    }
    expect(await commit({kind: "table.create", sheetId: sheet1Id, start: {row: 0, col: 0}, end: {row: 1, col: 1}, name: "Sales"})).toBe("committed");
    const sourceTable = Object.values(doc().tables)[0];
    expect(sourceTable).toBeDefined();
    expect(await commit({kind: "name.setRange", name: "LocalAmount", sheetId: sheet1Id,
      start: {row: 1, col: 1}, scope: {kind: "worksheet", sheetId: sheet1Id}})).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 2, "='Data'!B2+SUM(Sales[Amount])")).toBe("committed");
    expect(await write(commit, sheet1Id, 1, 2, "=LocalAmount")).toBe("committed");
    expect(await commit({kind: "cells.format", sheetId: sheet1Id,
      writes: [{row: 0, col: 2, format: {bold: true, bgColor: "#d9ead3"}}]})).toBe("committed");
    expect(await commit({kind: "dataValidation.create", sheetId: sheet1Id, definition: {
      ranges: [{start: {row: 0, col: 3}, end: {row: 0, col: 3}}],
      condition: {kind: "list", source: {kind: "range", sheetId: sheet1Id, range: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}}},
      invalidBehavior: "reject", allowBlank: true,
    }})).toBe("committed");
    const validationId = doc().sheets[sheet1Id].dataValidationRules![0].id;
    expect(await commit({kind: "conditionalFormat.create", sheetId: sheet1Id, definition: {
      ranges: [{start: {row: 0, col: 3}, end: {row: 0, col: 3}}],
      condition: {type: "formula", formula: "='Data'!B2>0"}, format: {textColor: "#137333"},
    }})).toBe("committed");
    const conditionalFormatId = doc().sheets[sheet1Id].conditionalFormats![0].id;
    expect(await commit({kind: "sheet.setPrintSettings", sheetId: sheet1Id, settings: {
      ...DEFAULT_WORKSHEET_PRINT_SETTINGS, orientation: "landscape", printArea: [{start: {row: 0, col: 0}, end: {row: 4, col: 3}}],
    }})).toBe("committed");
    expect(await commit({kind: "chart.create", definition: {sheetId: sheet1Id, name: "Sales Chart", zIndex: 1,
      anchor: {cell: {row: 4, col: 0}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: normalizeChartSpec({source: {kind: "table", tableId: sourceTable.id, orientation: "columns"},
        categorySource: {sheetId: sheet1Id, range: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}}}),
    }})).toBe("committed");
    const sourceChart = Object.values(doc().sheetObjects)[0];
    expect(await commit({kind: "sheet.duplicate", sheetId: sheet1Id, beforeSheetId: sheet1Id})).toBe("committed");
    const copiedSheetId = doc().sheetOrder.find(id => id !== sheet1Id)!;
    expect(copiedSheetId).toBeDefined();
    expect(doc().sheetOrder).toEqual([copiedSheetId, sheet1Id]);
    expect(doc().sheets[copiedSheetId].name).toBe("Data (2)");
    expect(runtime.snapshot().cell(copiedSheetId, {row: 0, col: 2})).toMatchObject({
      input: "='Data (2)'!B2+SUM(Sales_2[Amount])", format: {bold: true, bgColor: "#d9ead3"},
    });
    expect(unwrap(runtime.snapshot().cell(copiedSheetId, {row: 0, col: 2})?.value)).toBe(24);
    expect(runtime.snapshot().cell(copiedSheetId, {row: 1, col: 2})?.input).toBe("=LocalAmount");
    expect(unwrap(runtime.snapshot().cell(copiedSheetId, {row: 1, col: 2})?.value)).toBe(12);
    expect(Object.values(doc().namedRanges).find(name => name.name === "LocalAmount" && name.scope?.kind === "worksheet" && name.scope.sheetId === copiedSheetId)).toMatchObject({
      name: "LocalAmount", sheetId: copiedSheetId, scope: {kind: "worksheet", sheetId: copiedSheetId}, start: {row: 1, col: 1}, end: {row: 1, col: 1},
    });
    const copiedTable = Object.values(doc().tables).find(table => table.sheetId === copiedSheetId);
    expect(copiedTable).toMatchObject({name: "Sales_2", sheetId: copiedSheetId});
    expect(copiedTable?.id).not.toBe(sourceTable.id);
    const copiedSheet = doc().sheets[copiedSheetId];
    expect(copiedSheet.dataValidationRules?.[0]).toMatchObject({condition: {kind: "list", source: {kind: "range", sheetId: copiedSheetId}}});
    expect(copiedSheet.dataValidationRules?.[0]?.id).not.toBe(validationId);
    expect(copiedSheet.conditionalFormats?.[0]).toMatchObject({condition: {type: "formula", formula: "='Data (2)'!B2>0"}});
    expect(copiedSheet.conditionalFormats?.[0]?.id).not.toBe(conditionalFormatId);
    expect(copiedSheet.printSettings).toMatchObject({orientation: "landscape", printArea: [{start: {row: 0, col: 0}, end: {row: 4, col: 3}}]});
    const copiedChart = Object.values(doc().sheetObjects).find(object => object.sheetId === copiedSheetId && object.kind === "chart");
    expect(copiedChart?.id).not.toBe(sourceChart.id);
    expect(copiedChart).toMatchObject({name: "Sales Chart (2)", chart: {source: {kind: "table", tableId: copiedTable?.id}, categorySource: {sheetId: copiedSheetId}}});
    expect(await commit({kind: "sheet.duplicate", sheetId: sheet1Id, beforeSheetId: null})).toBe("committed");
    const secondCopyId = doc().sheetOrder.find(id => id !== sheet1Id && id !== copiedSheetId)!;
    expect(doc().sheets[secondCopyId].name).toBe("Data (3)");
    const beforeInvalidCopy = doc();
    expect(await commit({kind: "sheet.duplicate", sheetId: "missing-sheet", beforeSheetId: null})).toBe("rejected");
    expect(await commit({kind: "sheet.duplicate", sheetId: sheet1Id, beforeSheetId: -1} as unknown as WorkbookCommand)).toBe("rejected");
    expect(doc()).toEqual(beforeInvalidCopy);
    const restored = JSON.parse(JSON.stringify(doc()));
    expect(restored.sheetOrder).toEqual(doc().sheetOrder);
    expect(restored.sheets[copiedSheetId]?.name).toBe("Data (2)");
    expect(restored.tables?.[copiedTable!.id]?.sheetId).toBe(copiedSheetId);
  });
});

it("copies local names that target another worksheet without retargeting them", async () => {
  await scenario(async (runtime, commit) => {
    const targetSheetId = await addSheet(runtime, commit, "Sheet2");
    expect(await write(commit, targetSheetId, 0, 0, "42")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "ExternalTarget", sheetId: targetSheetId,
      start: {row: 0, col: 0}, scope: {kind: "worksheet", sheetId: sheet1Id}})).toBe("committed");
    expect(await commit({kind: "sheet.duplicate", sheetId: sheet1Id, beforeSheetId: null})).toBe("committed");
    const doc = runtime.snapshot().document();
    const copiedSheetId = doc.sheetOrder.find(id => id !== sheet1Id && id !== targetSheetId)!;
    expect(copiedSheetId).toBeDefined();
    expect(Object.values(doc.namedRanges).find(name => name.name === "ExternalTarget" && name.scope?.kind === "worksheet" && name.scope.sheetId === copiedSheetId)).toMatchObject({sheetId: targetSheetId, scope: {kind: "worksheet", sheetId: copiedSheetId}});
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
        for (let row = 0; row < 5; row++) for (let col = 0; col < 4; col++) {
          expect(loaded.runtime.snapshot().cell(sheetId, {row, col})).toEqual(runtime.snapshot().cell(sheetId, {row, col}));
        }
      }
    } finally {loaded.runtime.dispose();}
    return result.status;
  }
  try {await run(runtime, commit);} finally {runtime.dispose();}
}
