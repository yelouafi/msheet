import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";

it("resolves historical and live table callers without creating cells or publishing", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  try {
    for (const [row, name, headers] of [[1, "T", ["Amount", "Probe"]], [4, "U", ["Probe", "Amount"]]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.map((input, i) => ({row, col: i + 1, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 2}});
    }
    await commit({kind: "name.setFormula", sheetId, name: "CurrentAmount", baseCell: {row: 0, col: 0}, refersTo: "=[@Amount]"});
    await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    const before = runtime.snapshot(), document = before.document();
    const key = Object.keys(document.namedRanges)[0];
    expect(before.definedNameFormula(key, sheetId, {row: 2, col: 2})).toEqual({input: "=Sheet1!$B3", referenceSheetId: sheetId});
    expect(before.definedNameFormula(key, sheetId, {row: 5, col: 1})).toEqual({input: "=[@Amount]", referenceSheetId: sheetId});
    expect(before.cell(sheetId, {row: 2, col: 2})?.input).toBe("");
    expect(runtime.snapshot()).toBe(before);
    expect(before.document()).toEqual(document);
    await commit({kind: "sheet.rename", sheetId, name: "Renamed Sheet"});
    expect(runtime.snapshot().definedNameFormula(key, sheetId, {row: 2, col: 2})).toEqual({input: "='Renamed Sheet'!$B3", referenceSheetId: sheetId});
    expect(before.definedNameFormula(key, sheetId, {row: 2, col: 2})).toEqual({input: "=Sheet1!$B3", referenceSheetId: sheetId});
    await commit({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "7"}, {row: 2, col: 2, input: "=CurrentAmount"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 7});
  } finally {runtime.dispose();}
});

it("selects exact stored name identities and translates relative bases with validated callers", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  try {
    expect(await runtime.execute({kind: "sheet.create", name: "Other"})).toMatchObject({status: "committed"});
    for (const scope of [{kind: "workbook" as const}, {kind: "worksheet" as const, sheetId}]) {
      expect(await runtime.execute({kind: "name.setFormula", sheetId, name: "Relative", scope,
        baseCell: {row: 1, col: 1}, refersTo: scope.kind === "workbook" ? "=A1+$C$4" : "=2"})).toMatchObject({status: "committed"});
    }
    const snapshot = runtime.snapshot(), names = snapshot.document().namedRanges;
    for (const [key, name] of Object.entries(names)) {
      expect(snapshot.definedNameFormula(key, sheetId, {row: 3, col: 2})).toEqual({input: name.scope?.kind === "worksheet" ? "=2" : "=B3+$C$4", referenceSheetId: sheetId});
      const other = snapshot.definedNameFormula(key, "sheet-2", {row: 3, col: 2});
      expect(other).toEqual({input: name.scope?.kind === "worksheet" ? "=2" : "=B3+$C$4",
        referenceSheetId: name.scope?.kind === "worksheet" ? sheetId : "sheet-2"});
      expect(Object.isFrozen(other)).toBe(true);
    }
    expect(snapshot.definedNameFormula("missing", sheetId, {row: 0, col: 0})).toBeNull();
    expect(snapshot.definedNameFormula("__proto__", sheetId, {row: 0, col: 0})).toBeNull();
    expect(() => snapshot.definedNameFormula(Object.keys(names)[0], "missing", {row: 0, col: 0})).toThrow();
    expect(() => snapshot.definedNameFormula(Object.keys(names)[0], sheetId, {row: 12, col: 0})).toThrow();
    expect(runtime.snapshot()).toBe(snapshot);
  } finally {runtime.dispose();}
});
