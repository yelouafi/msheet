import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1";
const range = (row: number, col = 0) => ({start: {row, col}, end: {row, col}});
const cf = (row: number): WorkbookCommand => ({kind: "conditionalFormat.create", sheetId, definition: {
  ranges: [range(row)], condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}}});
it("rejects out-of-grid merges and out-of-worksheet rule commands without consuming identities", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {}), before = runtime.snapshot().document(), observe = vi.fn();
  const unsubscribe = runtime.subscribe(observe);
  try {
    const commands: WorkbookCommand[] = [
      {kind: "cells.merge", sheetId, range: {start: {row: 3, col: 0}, end: {row: 4, col: 0}}, mode: "all", coveredContent: "reject"},
      cf(1048576),
      {kind: "dataValidation.create", sheetId, definition: {ranges: [range(0)], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "list", source: {kind: "reference", formula: "=$B$1048577:$B$1048577"}, formulaAnchor: {row: 0, col: 0}}}},
    ];
    for (const command of commands) {
      expect((await runtime.execute(command)).status, command.kind).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(before);
    }
    expect(observe).not.toHaveBeenCalled();
    expect((await runtime.execute(cf(0))).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(0, 1)], allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["yes", "no"]}}}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats?.[0].id).toBe("rule-1");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0].id).toBe("rule-2");
  } finally {unsubscribe(); runtime.dispose();}
});
it("uses each worksheet's effective grid for table creation and resize", async () => {
  const source = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  let document;
  try {
    expect((await source.execute({kind: "sheet.create", name: "Expanded"})).status).toBe("committed");
    document = JSON.parse(JSON.stringify(source.snapshot().document()));
  } finally {source.dispose();}
  document.sheets["sheet-2"].gridRows = 8; document.sheets["sheet-2"].gridCols = 8;
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 4, columns: 4});
    expect(runtime.snapshot().sheet("sheet-2")).toMatchObject({rows: 8, columns: 8});
    expect((await runtime.execute({kind: "table.create", sheetId, name: "SmallGridTable", start: {row: 0, col: 0}, end: {row: 1, col: 1}})).status).toBe("committed");
    const before = runtime.snapshot().document();
    for (const command of [
      {kind: "table.create", sheetId, name: "OutsideSmallGrid", start: {row: 4, col: 0}, end: {row: 5, col: 1}},
      {kind: "table.resizeRows", tableId: "table-1", bodyRows: 4, newRowsPolicy: "preserve", totalsContentPolicy: "reject"},
    ] as const) {
      expect((await runtime.execute(command)).status, command.kind).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(before);
    }
    const restored = loadWorkbookRuntime(JSON.parse(JSON.stringify(before)), {}, () => {});
    expect(restored.status).toBe("loaded");
    if (restored.status === "loaded") {expect(restored.runtime.snapshot().document()).toEqual(before); restored.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("preflights named targets and chart anchors before publishing or consuming object IDs", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {}), before = runtime.snapshot().document();
  const definition = {sheetId, name: "Chart", zIndex: 0, anchor: {cell: {row: 4, col: 0}, offsetX: 0, offsetY: 0, width: 200, height: 120}, chart: {type: "column" as const}};
  try {
    for (const command of [
      {kind: "name.setRange", name: "OutsideRange", sheetId, start: {row: 4, col: 0}},
      {kind: "name.setFormula", name: "OutsideFormula", sheetId, baseCell: {row: 0, col: 4}, refersTo: "=1"},
      {kind: "chart.create", definition},
    ] as const) {
      expect((await runtime.execute(command)).status, command.kind).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(before);
    }
    expect((await runtime.execute({kind: "chart.create", definition: {...definition, anchor: {...definition.anchor, cell: {row: 1, col: 1}}}})).status).toBe("committed");
    expect(runtime.snapshot().object("object-1")).toMatchObject({anchor: {cell: {row: 1, col: 1}}});
    const created = runtime.snapshot().document();
    expect((await runtime.execute({kind: "chart.update", objectId: "object-1", definition: {...definition, anchor: {...definition.anchor, cell: {row: 0, col: 4}}}})).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(created);
  } finally {runtime.dispose();}
});
it("validates both name endpoints against their own sheet and retains valid boundary bases", async () => {
  const source = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  let document;
  try {
    await source.execute({kind: "sheet.create", name: "Larger"});
    document = JSON.parse(JSON.stringify(source.snapshot().document()));
  } finally {source.dispose();}
  document.sheets["sheet-2"].gridRows = 8; document.sheets["sheet-2"].gridCols = 8;
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    for (const command of [
      {kind: "name.setRange", name: "LastCell", sheetId: "sheet-2", start: {row: 7, col: 7}},
      {kind: "name.setFormula", name: "BoundaryBase", sheetId: "sheet-2", baseCell: {row: 7, col: 7}, refersTo: "=1"},
    ] as const) expect((await runtime.execute(command)).status).toBe("committed");
    const before = runtime.snapshot().document(), observe = vi.fn(), unsubscribe = runtime.subscribe(observe);
    try {
      for (const command of [
        {kind: "name.setRange", name: "LastCell", sheetId, start: {row: 0, col: 0}, end: {row: 4, col: 0}},
        {kind: "name.setRange", name: "LastCell", sheetId, start: {row: 0, col: 4}, end: {row: 0, col: 0}},
        {kind: "name.setFormula", name: "BoundaryBase", sheetId, baseCell: {row: 0, col: 4}, refersTo: "=2"},
      ] as const) {
        expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "invalidName"});
        expect(runtime.snapshot().document()).toEqual(before);
      }
      expect(observe).not.toHaveBeenCalled();
    } finally {unsubscribe();}
    const restored = loadWorkbookRuntime(JSON.parse(JSON.stringify(before)), {}, () => {});
    expect(restored.status).toBe("loaded");
    if (restored.status === "loaded") {expect(restored.runtime.snapshot().document()).toEqual(before); restored.runtime.dispose();}
  } finally {runtime.dispose();}
});
