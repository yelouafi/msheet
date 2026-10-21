import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";
it("renames formula and chart named-range sources while preserving resolved values", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await runtime.execute({kind: "sheet.create", name: "Sheet2"});
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "20"}]});
    expect((await runtime.execute({kind: "name.setRange", name: "Choices", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}})).status).toBe("committed");
    await runtime.execute({kind: "cells.edit", sheetId: "sheet-2", row: 0, col: 0, input: "=SUM(Choices)"});
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId: "sheet-2", name: "Chart", zIndex: 0,
      anchor: {cell: {row: 2, col: 0}, offsetX: 0, offsetY: 0, width: 480, height: 288},
      chart: {type: "column", source: {kind: "namedRange", name: "Choices", orientation: "columns"}}}})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 30});
    const before = runtime.snapshot().document();
    const chartData = runtime.snapshot().chartData("object-1");
    expect(chartData).not.toBeNull();
    const result = await runtime.execute({kind: "name.rename", name: "Choices", newName: "RenamedChoices"});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})).toMatchObject({input: "=SUM(RenamedChoices)", value: {kind: "number", value: 30}});
    expect(runtime.snapshot().object("object-1")).toMatchObject({chart: {source: {kind: "namedRange", name: "RenamedChoices"}}});
    // Source identity belongs to the object snapshot; chartData carries the
    // resolved category/series samples from that same captured version.
    expect(runtime.snapshot().chartData("object-1")).toEqual(chartData);
    if (result.status !== "committed") throw Error("Expected rename commit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("renames names in imported table templates totals and conditional formats before growing followers", async () => {
  let runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const range = {start: {row: 1, col: 0}, end: {row: 1, col: 0}}, tableId = "table-1";
  try {
    await runtime.execute({kind: "cells.edit", sheetId, row: 0, col: 2, input: "5"});
    expect((await runtime.execute({kind: "name.setRange", name: "Limit", sheetId, start: {row: 0, col: 2}, end: {row: 0, col: 2}})).status).toBe("committed");
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "Input"}, {row: 0, col: 1, input: "Derived"}, {row: 1, col: 0, input: "One"}]});
    expect((await runtime.execute({kind: "table.create", sheetId, name: "LimitTable", start: {row: 0, col: 0}, end: {row: 1, col: 1}})).status).toBe("committed");
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=Limit"});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    document.tables[tableId].columns[1].total = {function: "sum", customFormula: "=Limit"};
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected imported table metadata");
    runtime.dispose(); runtime = loaded.runtime;
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range],
      condition: {type: "formula", formula: "=Limit>0"}, format: {bgColor: "#dcfce7"}}})).status).toBe("committed");
    expect(runtime.snapshot().formats(sheetId, range)[0].format).toMatchObject({bgColor: {hex: "#dcfce7"}});
    expect((await runtime.execute({kind: "name.rename", name: "Limit", newName: "RenamedLimit"})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1]).toMatchObject({calculatedFormula: "=RenamedLimit", total: {customFormula: "=RenamedLimit"}});
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats?.[0]?.condition).toEqual({type: "formula", formula: "=RenamedLimit>0"});
    expect(runtime.snapshot().formats(sheetId, range)[0].format).toMatchObject({bgColor: {hex: "#dcfce7"}});
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 2, col: 0, input: "Two"})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})).toMatchObject({input: "=RenamedLimit", value: {kind: "number", value: 5}});
  } finally {runtime.dispose();}
});
it("writes formula-like literal text and formatting without formula interpretation", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    expect((await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=North", interpretation: "text"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "'=North", value: "=North", source: {kind: "text"}, format: {bold: true}});
    const editorInput = runtime.snapshot().cellEditorInput(sheetId, {row: 0, col: 0});
    expect(editorInput).toBe("'=North");
    await runtime.execute({kind: "cells.edit", sheetId, row: 0, col: 0, input: editorInput});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "'=North", value: "=North", source: {kind: "text"}, format: {bold: true}});
  } finally {runtime.dispose();}
});
it("preserves conditional-format coverage and effective colors through a leading row insertion", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 1, col: 1, input: "Done"}, {row: 2, col: 1, input: "Todo"}]});
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}], condition: {type: "formula", formula: '=$B2="Done"'}, format: {bgColor: "#fce8e6"},
    }})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");
    const range = {start: {row: 2, col: 0}, end: {row: 3, col: 0}};
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats?.[0]).toMatchObject({ranges: [range],
      condition: {type: "formula", formula: '=$B3="Done"'}, format: {bgColor: "#fce8e6"}});
    expect(runtime.snapshot().formats(sheetId, range).map(entry => entry.format?.bgColor)).toEqual([{hex: "#fce8e6"}, undefined]);
  } finally {runtime.dispose();}
});
