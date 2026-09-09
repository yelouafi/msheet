import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", tableId = "table-1";
it.each(["range.copy", "range.paste"] as const)("%s preserves canonical text and metadata while inferring a mixed pasted column", async kind => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
      {row: 0, col: 4, input: "'001"}, {row: 1, col: 4, input: "=D2*3"},
    ]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 4, format: {bold: true}}]});
    await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    const sourceRange = {start: {row: 0, col: 4}, end: {row: 1, col: 4}}, targetStart = {row: 1, col: 1};
    const command = kind === "range.copy" ? {kind, sourceSheetId: sheetId, sourceRange, targetSheetId: sheetId, targetStart}
      : {kind, source: runtime.snapshot().captureRange(sheetId, sourceRange), targetSheetId: sheetId, targetStart};
    expect((await runtime.execute(command)).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1]).toMatchObject({calculatedFormula: "=A2*3", calculatedFormulaOverrides: {1: true}});
    expect(runtime.snapshot().cell(sheetId, targetStart)).toMatchObject({input: "'001", value: "001", source: {kind: "text"}});
    expect(runtime.snapshot().format(sheetId, targetStart).format?.bold).toBe(true);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 9});
  } finally {runtime.dispose();}
});
it("retains combined conditional-format bindings through multi-region table inference", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"}, {row: 3, col: 0, input: "4"},
      {row: 0, col: 4, input: "=D1*2"}, {row: 2, col: 4, input: "=D3*2"},
    ]});
    await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 3, col: 1}});
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 4}, end: {row: 2, col: 4}}], condition: {type: "formula", formula: "=D1>0"}, format: {bold: true},
    }})).status).toBe("committed");
    const sources = [0, 2].map(row => runtime.snapshot().captureRange(sheetId, {start: {row, col: 4}, end: {row, col: 4}}));
    expect((await runtime.execute({kind: "range.pasteRegions", sources, targetSheetId: sheetId, targetStart: {row: 1, col: 1}})).status).toBe("committed");
    const rules = runtime.snapshot().document().sheets[sheetId].conditionalFormats!;
    expect(rules).toHaveLength(2); expect(rules[1].formulaBindings?.[0].bindings).toHaveLength(2);
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBe("=A2*2");
    expect(runtime.snapshot().format(sheetId, {row: 1, col: 1}).format?.bold).toBe(true);
    expect(runtime.snapshot().format(sheetId, {row: 3, col: 1}).format?.bold).toBe(true);
    expect(runtime.snapshot().format(sheetId, {row: 2, col: 1}).format?.bold).not.toBe(true);
  } finally {runtime.dispose();}
});
it("cancels scheduled multi-region table inference without publishing any region", async () => {
  let armed = false, release!: () => void, reached!: () => void;
  const pause = new Promise<void>(resolve => {release = resolve;});
  const checkpoint = new Promise<void>(resolve => {reached = resolve;});
  const runtime = createWorkbookRuntime({rows: 500, cols: 6, preparationScheduler: async () => {
    if (armed) {reached(); await pause;}
  }}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "99"}, {row: 2, col: 4, input: "=2"}]});
    await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 399, col: 1}});
    const sources = [0, 2].map(row => runtime.snapshot().captureRange(sheetId, {start: {row, col: 4}, end: {row, col: 4}}));
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    armed = true;
    const command = {kind: "range.pasteRegions" as const, sources, targetSheetId: sheetId, targetStart: {row: 1, col: 1}};
    const pending = runtime.execute(command);
    await checkpoint;
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
    expect(runtime.cancelPendingCommands()).toBe(true);
    expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
    armed = false; release();
    expect((await runtime.execute(command)).status).toBe("committed");
    expect(publications).toBe(1);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 99});
    expect(runtime.snapshot().cell(sheetId, {row: 399, col: 1})?.value).toEqual({kind: "number", value: 2});
  } finally {release(); runtime.dispose();}
});
