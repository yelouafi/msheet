import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";

it("preserves original calculated scalar validation and overlapping blank rules through reload", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {}), sheetId = "sheet-1";
  const condition = {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "literal", value: 1}} as const;
  const write = (target: WorkbookRuntime, row: number, input: string) => target.execute({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});
  const reject = async (target: WorkbookRuntime, row: number, input: string) => {
    const before = target.snapshot();
    expect(await write(target, row, input)).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(target.snapshot()).toBe(before);
  };
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 4, col: 0}}], condition, allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    expect((await write(runtime, 0, "=1+1")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "=1+1", value: {kind: "number", value: 2}});
    await reject(runtime, 1, "=1/2"); await reject(runtime, 2, '="text"');
    expect((await write(runtime, 3, '=""')).status).toBe("committed");
    await reject(runtime, 4, "=1/0");
    const beforeOverride = runtime.snapshot().document();
    const override = await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}], condition, allowBlank: false, invalidBehavior: "reject",
    }});
    expect(override.status).toBe("committed");
    await reject(runtime, 3, '=""');
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(document.sheets[sheetId].dataValidationRules).toMatchObject([
      {condition, allowBlank: true}, {condition, allowBlank: false},
    ]);
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw new Error("Expected numeric validation reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      await reject(loaded.runtime, 1, "=1/2"); await reject(loaded.runtime, 2, '="text"');
      await reject(loaded.runtime, 3, '=""'); await reject(loaded.runtime, 4, "=1/0");
      expect((await write(loaded.runtime, 3, "=2+2")).status).toBe("committed");
    } finally {loaded.runtime.dispose();}
    if (override.status !== "committed") throw new Error("Expected stricter blank rule");
    expect((await runtime.restore(override.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(beforeOverride);
    expect((await write(runtime, 3, '=""')).status).toBe("unchanged");
    expect((await runtime.restore(override.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(document);
    await reject(runtime, 3, '=""');
  } finally {runtime.dispose();}
});
