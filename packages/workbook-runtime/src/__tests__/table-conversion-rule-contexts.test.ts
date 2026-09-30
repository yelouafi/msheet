import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it.each(["conditional-format", "data-validation"] as const)("preserves each table's column context when converting a shared %s", async kind => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"}); return result;};
  try {
    for (const [row, name, headers, values] of [[1, "T", ["Amount", "Probe"], ["1", "2"]], [4, "U", ["Probe", "Amount"], ["2", "-1"]]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.flatMap((input, i) => [{row, col: i + 1, input}, {row: row + 1, col: i + 1, input: values[i]}])});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 2}});
    }
    const ranges = [2, 5].map(row => ({start: {row, col: 1}, end: {row, col: 2}}));
    await commit(kind === "conditional-format" ? {kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula: "=[@Amount]>0"}, format: {italic: true}}}
      : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=[@Amount]>0", formulaAnchor: ranges[0].start}, allowBlank: false, invalidBehavior: "reject"}});
    const before = runtime.snapshot();
    const converted = await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    if (converted.status !== "committed") throw Error("Expected conversion");
    const document = runtime.snapshot().document();
    const verify = async () => {
      if (kind === "conditional-format") {
        for (const col of [1, 2]) {
          expect(runtime.snapshot().format(sheetId, {row: 2, col}).format?.italic).toBe(true);
          expect(runtime.snapshot().format(sheetId, {row: 5, col}).format?.italic).not.toBe(true);
        }
      } else {
        const unchanged = runtime.snapshot();
        expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 1, input: "9"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
        expect(runtime.snapshot()).toBe(unchanged);
      }
    };
    await verify();
    await runtime.restore(converted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(converted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(document); await verify();
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
    await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "3"}]});
    if (kind === "conditional-format") for (const col of [1, 2]) expect(runtime.snapshot().format(sheetId, {row: 5, col}).format?.italic).toBe(true);
    else await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 1, input: "9"}]});
  } finally {runtime.dispose();}
});

it("preserves caller-specific implicit table references in a named formula through conversion and reload", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"}); return result;};
  try {
    for (const [row, name, headers, values] of [[1, "T", ["Amount", "Probe"], ["1", ""]], [4, "U", ["Probe", "Amount"], ["", "-1"]]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.flatMap((input, i) => [{row, col: i + 1, input}, {row: row + 1, col: i + 1, input: values[i]}])});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 2}});
    }
    await commit({kind: "name.setFormula", sheetId, name: "CurrentAmount", baseCell: {row: 0, col: 0}, refersTo: "=[@Amount]"});
    await commit({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "=CurrentAmount"}, {row: 5, col: 1, input: "=CurrentAmount"}]});
    const before = runtime.snapshot();
    expect(before.cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 1});
    expect(before.cell(sheetId, {row: 5, col: 1})?.value).toEqual({kind: "number", value: -1});
    const converted = await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    if (converted.status !== "committed") throw Error("Expected conversion");
    const document = runtime.snapshot().document();
    for (const point of [{row: 2, col: 2}, {row: 5, col: 1}]) expect(runtime.snapshot().cell(sheetId, point)?.value).toEqual(before.cell(sheetId, point)?.value);
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
    await runtime.restore(converted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(converted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(document);
    await commit({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "7"}, {row: 5, col: 2, input: "3"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 7});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 1})?.value).toEqual({kind: "number", value: 3});
  } finally {runtime.dispose();}
});
