import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookHistoryChange} from "../index";
const sheetId = "sheet-1";
async function fixture() {
  let evaluations = 0;
  const formulaFunctionPacks = [{functions: [{id: "watch", canonicalName: "WATCH", category: "test",
    impl: () => {evaluations++; return {kind: "number" as const, value: 7};}}]}];
  const runtime = createWorkbookRuntime({rows: 8, cols: 8, formulaFunctionPacks}, () => {});
  const result = await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "original"}, {row: 1, col: 0, input: "=A1"}, {row: 2, col: 0, input: "=WATCH()"},
  ]});
  if (result.status !== "committed") throw new Error("Expected fixture commit");
  return {runtime, history: result.commit.history, formulaFunctionPacks, evaluations: () => evaluations};
}

it("exposes frozen opaque history handles and restores only within their originating runtime", async () => {
  const {runtime, evaluations} = await fixture();
  const foreign = createWorkbookRuntime({}, () => {});
  try {
    const before = runtime.snapshot().document();
    const changed = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "after"}]});
    if (changed.status !== "committed") throw new Error("Expected changed cell");
    const handle = changed.commit.history, calls = evaluations();
    expect(Object.isFrozen(handle)).toBe(true);
    expect(Reflect.ownKeys(handle)).toEqual([]);
    for (const name of ["replaceDocument", "restoreCellSnapshot", "restoreCellRangeSnapshot", "read", "prepare"])
      expect(name in runtime).toBe(false);
    const after = runtime.snapshot().document();
    expect((await runtime.restore(handle, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("original");
    expect(evaluations()).toBe(calls);
    expect((await runtime.restore(handle, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    expect(evaluations()).toBe(calls);
    const foreignBefore = foreign.snapshot();
    expect((await foreign.restore(handle, "undo")).status).toBe("rejected");
    expect(foreign.snapshot()).toBe(foreignBefore);
  } finally {runtime.dispose(); foreign.dispose();}
});

it("rejects raw snapshot shapes and forged or foreign handles without publication or recalculation", async () => {
  const {runtime, evaluations} = await fixture();
  const foreign = await fixture();
  try {
    const before = runtime.snapshot(), document = before.document(), calls = evaluations();
    const saved = vi.fn(), observed = vi.fn();
    runtime.subscribe(commit => saved(commit.after.document()));
    runtime.subscribe(observed);
    // Raw cell/range restoration was removed from the public architecture.
    // Neither historical payload shapes nor copied opaque handles grant authority.
    const forged = [
      {sheetId, row: -1, col: 0, snapshot: {input: "original", value: "original"}},
      {input: undefined, value: null},
      {sheetId, cells: {"0,0": {input: "original", value: "original"}}, sheetGridSizes: undefined},
      {sheetId, cells: {"0,0,junk": {input: "original", value: "original"}}},
      Object.freeze({}), {...foreign.history}, foreign.history,
    ];
    for (const candidate of forged) {
      expect((await runtime.restore(candidate as WorkbookHistoryChange, "undo")).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().document()).toEqual(document);
      expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toBe("original");
      expect(evaluations()).toBe(calls);
      expect(observed).not.toHaveBeenCalled();
      expect(saved).not.toHaveBeenCalled();
    }
  } finally {runtime.dispose(); foreign.runtime.dispose();}
});

it("loads nested cell data and sheet order without retaining caller-owned references", async () => {
  const {runtime: source, formulaFunctionPacks} = await fixture();
  const input = JSON.parse(JSON.stringify(source.snapshot().document()));
  const loaded = loadWorkbookRuntime(input, {formulaFunctionPacks}, () => {});
  source.dispose();
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    input.sheets[sheetId].cells[0].data.content.input = "caller mutation";
    input.sheetOrder.length = 0;
    expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("original");
    expect(loaded.runtime.snapshot().document().sheetOrder).toEqual([sheetId]);
  } finally {loaded.runtime.dispose();}
});

it("continues generated sheet identities after loading a sparse sheet set", async () => {
  const source = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  for (let id = 2; id <= 9; id++) expect((await source.execute({kind: "sheet.create", name: `Sheet${id}`})).status).toBe("committed");
  for (let id = 1; id <= 8; id++) expect((await source.execute({kind: "sheet.delete", sheetId: `sheet-${id}`})).status).toBe("committed");
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(source.snapshot().document())), {}, () => {});
  source.dispose();
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().document().sheetOrder).toEqual(["sheet-9"]);
    expect((await loaded.runtime.execute({kind: "sheet.create", name: "Next"})).status).toBe("committed");
    expect(loaded.runtime.snapshot().document().sheetOrder).toEqual(["sheet-9", "sheet-10"]);
  } finally {loaded.runtime.dispose();}
});

it("rejects an empty sheet order before creating a candidate runtime", async () => {
  const {runtime, formulaFunctionPacks} = await fixture();
  try {
    const before = runtime.snapshot(), reporter = vi.fn();
    const rejected = loadWorkbookRuntime({...before.document(), sheetOrder: []}, {formulaFunctionPacks}, reporter);
    expect(rejected).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(rejected).not.toHaveProperty("runtime");
    expect(reporter).not.toHaveBeenCalled();
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("clears formatting, borders and conditional formats in one commit while preserving validation and content", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  const range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
  try {
    expect((await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "kept"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]},
      {kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "top", style: {color: "#dc2626", lineStyle: "solid", width: 2}}]},
      {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range], condition: {type: "formula", formula: "=TRUE"}, format: {italic: true}}},
      {kind: "dataValidation.create", sheetId, definition: {ranges: [range], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "list", source: {kind: "literal", values: ["kept"]}}}},
    ]})).status).toBe("committed");
    const before = runtime.snapshot(), observed = vi.fn();
    const stop = runtime.subscribe(observed);
    const result = await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [range]});
    stop();
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected formatting clear");
    expect(observed).toHaveBeenCalledOnce();
    const after = runtime.snapshot();
    expect(after.revision).toBe(before.revision + 1);
    expect(after.cell(sheetId, {row: 0, col: 0})?.input).toBe("kept");
    expect(after.cell(sheetId, {row: 0, col: 0})?.format).toBeUndefined();
    expect(after.sheet(sheetId).borderEdges["h:0:0"]).toBeUndefined();
    expect(after.sheet(sheetId).conditionalFormats ?? []).toHaveLength(0);
    expect(after.sheet(sheetId).dataValidationRules).toEqual(before.sheet(sheetId).dataValidationRules);
    expect(after.sheet(sheetId).dataValidationRules).toHaveLength(1);
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});

it("moves validation on an empty range across sheets with grid growth in one owned commit", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  const sourceRange = {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart = {row: 5, col: 5};
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Target"})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [sourceRange],
      allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["A", "B"]}}}})).status).toBe("committed");
    const before = runtime.snapshot(), observed = vi.fn();
    const stop = runtime.subscribe(observed);
    const pending = runtime.execute({kind: "range.move", sourceSheetId: sheetId, sourceRange, targetSheetId: "sheet-2", targetStart});
    sourceRange.end.row = 99; targetStart.row = 99;
    const result = await pending; stop();
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected validation move");
    expect(observed).toHaveBeenCalledOnce();
    const after = runtime.snapshot(), target = after.sheet("sheet-2");
    expect(after.revision).toBe(before.revision + 1);
    expect(after.sheet(sheetId).dataValidationRules ?? []).toHaveLength(0);
    expect(target.rows).toBe(6); expect(target.columns).toBe(6);
    expect(target.dataValidationRules).toHaveLength(1);
    expect(target.dataValidationRules?.[0]).toMatchObject({ranges: [{start: {row: 5, col: 5}, end: {row: 5, col: 5}}],
      condition: {kind: "list", source: {kind: "literal", values: ["A", "B"]}}});
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
