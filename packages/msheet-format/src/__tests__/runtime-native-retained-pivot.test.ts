import {readNativeTestFile} from "./helpers/native-test-file";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it.each([false, true])("retains manual Pivot captures through native bytes and history with refreshBoth=%s", async refreshBoth => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, ...options}, () => {});
  const adapter = new RuntimeMsheetFormatAdapter(options);
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [],
    measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  for (const command of [
    {kind: "sheet.create", name: "Reports"},
    {kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"},
      {row: 0, col: 3, input: "=RAND()"},
    ]},
    {kind: "pivot.create", name: "First", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}},
        fieldIds: ["amount"], refreshPolicy: "manual"}},
    {kind: "pivot.create", name: "Second", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition,
      source: {kind: "existing", sourceId: "pivot-source-1"}},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "33"}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot(), document = before.document();
  for (const row of [1, 9]) expect(before.cell("sheet-2", {row, col: 1})?.value).toEqual({kind: "number", value: 10});
  expect(document.results.pivots["pivot-1"].sourceSnapshot).toEqual(document.results.pivots["pivot-2"].sourceSnapshot);
  expect(document.results.formulaEvaluations["sheet-1"]).not.toEqual([]);
  const encoded = await adapter.export(document), originalBytes = encoded.bytes.slice();
  const decoded = await adapter.import(encoded.bytes);
  expect(encoded.diagnostics).toEqual([]);
  expect(decoded.diagnostics).toEqual([]);
  expect(decoded.document).toEqual(document);
  expect(JSON.parse(await readNativeTestFile(encoded.bytes))).toEqual(JSON.parse(await readNativeTestFile(originalBytes)));
  expect(JSON.parse(await readNativeTestFile((await adapter.export(decoded.document)).bytes))).toEqual(JSON.parse(await readNativeTestFile(originalBytes)));
  expect(runtime.snapshot()).toBe(before);
  const loaded = loadWorkbookRuntime(decoded.document, options, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 3})?.value)
      .toEqual(before.cell("sheet-1", {row: 0, col: 3})?.value);
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.input).toBe("33");
    for (const row of [1, 9]) expect(loaded.runtime.snapshot().cell("sheet-2", {row, col: 1})?.value)
      .toEqual({kind: "number", value: 10});
    const refreshed = await loaded.runtime.execute({kind: "pivot.refresh", pivotIds: refreshBoth ? ["pivot-1", "pivot-2"] : ["pivot-1"]});
    expect(refreshed.status).toBe("committed");
    if (refreshed.status !== "committed") throw Error(refreshed.status);
    const after = loaded.runtime.snapshot().document();
    // Raw runtime refresh targets explicit reports. A sibling may retain an
    // earlier capture even though both reports reference the same source owner.
    expect(loaded.runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 40});
    expect(loaded.runtime.snapshot().cell("sheet-2", {row: 9, col: 1})?.value)
      .toEqual({kind: "number", value: refreshBoth ? 40 : 10});
    if (refreshBoth) expect(after.results.pivots["pivot-1"].sourceSnapshot).toEqual(after.results.pivots["pivot-2"].sourceSnapshot);
    else expect(after.results.pivots["pivot-2"]).toEqual(document.results.pivots["pivot-2"]);
    expect((await adapter.import((await adapter.export(after)).bytes)).document).toEqual(after);
    await loaded.runtime.restore(refreshed.commit.history, "undo");
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    expect(JSON.parse(await readNativeTestFile((await adapter.export(loaded.runtime.snapshot().document())).bytes))).toEqual(JSON.parse(await readNativeTestFile(originalBytes)));
    await loaded.runtime.restore(refreshed.commit.history, "redo");
    expect(loaded.runtime.snapshot().document()).toEqual(after);
    expect(runtime.snapshot()).toBe(before);
  } finally {
    loaded.runtime.dispose();
    runtime.dispose();
  }
});
