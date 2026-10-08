import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
it("reloads an annotated dynamic array and recalculates its shape without retaining stale children", async () => {
  const runtime = createWorkbookRuntime({...options, rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  const adapter = new RuntimeWorkbookXlsxAdapter(options);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 5, input: "2"}, {row: 0, col: 0, input: "=SEQUENCE(F1,2,10,5)"},
    ]})).status).toBe("committed");
    const note = {author: "Ada", text: "This annotation stays after the spill shrinks"};
    expect((await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 1, col: 1, note}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 1, format: {bgColor: "#abcdef"}}]})).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document();
    const exported = await adapter.export(document);
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets[0].cells.find(cell => cell.row === 0 && cell.col === 0)?.formula)
      .toEqual({kind: "dynamic-array", expression: "SEQUENCE(F1,2,10,5)", reference: "A1:B2"});
    for (const [row, col, value] of [[0, 0, 10], [0, 1, 15], [1, 0, 20], [1, 1, 25]]) {
      const cell = decoded.workbook.sheets[0].cells.find(cell => cell.row === row && cell.col === col)!;
      expect(cell.value).toEqual({kind: "number", value});
      if (row || col) expect(cell.formula).toBeUndefined();
    }
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const full = loaded.runtime.snapshot().document();
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})).toMatchObject({
        value: {kind: "number", value: 25}, spill: {kind: "child", anchor: {row: 0, col: 0}}, note, format: {bgColor: "#abcdef"},
      });
      const shrunk = await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 5, input: "1"}]});
      expect(shrunk.status).toBe("committed");
      if (shrunk.status !== "committed") throw Error(shrunk.status);
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.spill).toEqual({kind: "anchor", width: 2, height: 1});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})).toMatchObject({value: null, note, format: {bgColor: "#abcdef"}});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.spill).toBeUndefined();
      const smaller = loaded.runtime.snapshot().document();
      const reimported = await adapter.import((await adapter.export(smaller)).bytes);
      expect(reimported.document.sheets[sheetId].cells.find(cell => cell.row === 1 && cell.col === 1)?.data)
        .toMatchObject({content: {kind: "literal", value: null}, note, format: {bgColor: "#abcdef"}});
      await loaded.runtime.restore(shrunk.commit.history, "undo");
      expect(loaded.runtime.snapshot().document()).toEqual(full);
      await loaded.runtime.restore(shrunk.commit.history, "redo");
      expect(loaded.runtime.snapshot().document()).toEqual(smaller);
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before);
    expect(before.document()).toEqual(document);
  } finally {runtime.dispose();}
});

it("retains a blocked array formula and recovers after clearing its reloaded obstruction", async () => {
  const runtime = createWorkbookRuntime(options, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 1, input: "occupied"}, {row: 0, col: 0, input: "=SEQUENCE(2,2)"},
    ]})).status).toBe("committed");
    const adapter = new RuntimeWorkbookXlsxAdapter(options), before = runtime.snapshot();
    expect(before.cell(sheetId, {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#SPILL!"});
    const exported = await adapter.export(before.document());
    expect(exported.diagnostics).toEqual([]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const blocked = loaded.runtime.snapshot().document();
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({
        input: "=SEQUENCE(2,2)", value: {kind: "error", type: "#SPILL!"},
      });
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.input).toBe("occupied");
      const clear = await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: ""}]});
      expect(clear.status).toBe("committed");
      if (clear.status !== "committed") throw Error(clear.status);
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.spill).toEqual({kind: "anchor", width: 2, height: 2});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 4});
      await loaded.runtime.restore(clear.commit.history, "undo");
      expect(loaded.runtime.snapshot().document()).toEqual(blocked);
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
