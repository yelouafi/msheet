import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookDocument} from "../index";

const sheetId = "sheet-1", target = {kind: "range" as const, sheetId};
const range = (endRow: number, endCol = 0) => ({start: {row: 0, col: 0}, end: {row: endRow, col: endCol}});

it("persists manual and filter-hidden row visibility with the document", async () => {
  await scenario(async (_runtime, commit) => {
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
    // Filter visibility belongs to a durable criterion, replacing the old
    // unowned setter that directly injected derived row flags.
    await commit(inputs(["Row", "keep", "keep", "keep", "exclude", "keep", "exclude"]));
    await commit({kind: "filter.set", target, range: range(6), hasHeaders: true, criteria: {0: {type: "equals", value: "keep"}}});
    return current => {
      expect(current.snapshot().document().sheets[sheetId].hiddenRows?.[2]).toBe(true);
      expect(current.snapshot().document().results.filteredRows[sheetId][4]).toBe(true);
      expect(current.snapshot().sheet(sheetId).hiddenRows).toEqual({2: true});
      expect(current.snapshot().sheet(sheetId).filteredRows).toEqual({4: true, 6: true});
      expect(current.snapshot().visibleRanges(sheetId, [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}])).toEqual([]);
    };
  });
});

it("persists range filters and reapplies them after restoring the document", async () => {
  await scenario(async (_runtime, commit) => {
    await commit(inputs(["Name", "Alpha", "Beta"]));
    await commit({kind: "filter.set", target, range: range(2), hasHeaders: true, criteria: {0: {type: "contains", value: "alp"}}});
    return current => {
      expect(current.snapshot().document().sheets[sheetId].filters?.default).toMatchObject({range: range(2), criteria: {0: {type: "contains", value: "alp"}}});
      expect(current.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
    };
  });
});

it("persists multi-select value-list filters", async () => {
  await scenario(async (_runtime, commit) => {
    await commit(inputs(["Status", "Open", "Closed", "Pending"]));
    await commit({kind: "filter.set", target, range: range(3), hasHeaders: true, criteria: {0: {type: "oneOf", values: ["Closed", "Open"]}}});
    return current => {
      expect(current.snapshot().document().sheets[sheetId].filters?.default.criteria[0]).toEqual({type: "oneOf", values: ["Closed", "Open"]});
      expect(current.snapshot().sheet(sheetId).filteredRows).toEqual({3: true});
    };
  });
});

it("persists color filters and reapplies them after restoring the document", async () => {
  await scenario(async (_runtime, commit) => {
    await commit(inputs(["Status", "Open", "Closed", "Pending"]));
    await commit({kind: "cells.format", sheetId, writes: [1, 3].map(row => ({row, col: 0, format: {bgColor: "#34A853"}}))});
    await commit({kind: "filter.set", target, range: range(3), hasHeaders: true, criteria: {0: {type: "color", target: "bgColor", color: "#34A853"}}});
    return current => {
      expect(current.snapshot().document().sheets[sheetId].filters?.default.criteria[0]).toEqual({type: "color", target: "bgColor", color: "#34a853"});
      expect(current.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
    };
  });
});

it("persists color sorts for filter ranges and records no-op color sorts", async () => {
  await scenario(async (_runtime, commit) => {
    await commit(inputs(["Status", "Open", "Closed", "Pending"]));
    await commit({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bgColor: "#34A853"}}]});
    await commit({kind: "filter.set", target, range: range(3), hasHeaders: true, criteria: {}});
    await commit({kind: "range.sort", sheetId, range: range(3), hasHeaders: true, keys: [{kind: "color", col: 0, target: "bgColor", color: "#34A853"}]});
    return current => {
      expect(current.snapshot().document().sheets[sheetId].filters?.default.sort).toEqual({kind: "color", col: 0, target: "bgColor", color: "#34a853"});
      expect([1, 2, 3].map(row => current.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual(["Open", "Closed", "Pending"]);
    };
  });
});

it("sorts filter-style ranges while translating localized formulas", async () => {
  await scenario(async (_runtime, commit) => {
    await commit({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr"}});
    await commit(inputs(["Valeur", "2", "1"]));
    await commit({kind: "cells.write", sheetId, writes: ["Formule", "=SOMME(A2;1)", "=SOMME(A3;1)"].map((input, row) => ({row, col: 1, input}))});
    await commit({kind: "filter.set", target, range: range(2, 1), hasHeaders: true, criteria: {}});
    await commit({kind: "range.sort", sheetId, range: range(2, 1), hasHeaders: true, keys: [{kind: "value", col: 0, order: "asc"}]});
    return current => {
      expect(current.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("1");
      expect(current.snapshot().cell(sheetId, {row: 1, col: 1})).toMatchObject({input: "=SUM(A2,1)", value: {kind: "number", value: 2}});
      expect(current.snapshot().cell(sheetId, {row: 2, col: 0})?.input).toBe("2");
      expect(current.snapshot().cell(sheetId, {row: 2, col: 1})).toMatchObject({input: "=SUM(A3,1)", value: {kind: "number", value: 3}});
    };
  });
});

const inputs = (values: string[]): WorkbookCommand => ({kind: "cells.write", sheetId, writes: values.map((input, row) => ({row, col: 0, input}))});

async function scenario(run: (runtime: WorkbookRuntime, commit: (command: WorkbookCommand) => Promise<void>) => Promise<(runtime: WorkbookRuntime) => void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  const saved: {document?: WorkbookDocument} = {};
  runtime.subscribe(commit => {saved.document = JSON.parse(JSON.stringify(commit.after.document()));});
  try {
    const check = await run(runtime, async command => {
      const before = runtime.snapshot().document(), result = await runtime.execute(command);
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected filter fixture command");
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    });
    check(runtime);
    expect(saved.document).toEqual(runtime.snapshot().document());
    const loaded = loadWorkbookRuntime(saved.document, {formulaFunctionPacks: [aggregates]}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected filtered document reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(saved.document); check(loaded.runtime);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}
