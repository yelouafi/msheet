import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../create-workbook-runtime";
import {SHEET_FIELD_OWNERSHIP} from "../model/field-ownership";
import {RANGE_TRANSFER_SHEET_FIELD_POLICY} from "../range-transfer-contract";
import {REFERENCE_MOVE_SHEET_FIELD_POLICY} from "../reference-move-document-contract";
import {validateWorkbookDocument} from "../validate-workbook-document";
const row = {sheetId: "sheet-1", row: 0, size: 72, baseSize: null};
async function fixture() {
  const runtime = createWorkbookRuntime({}, () => {});
  runtime.attachRowHeightResolver(() => ({updates: [{sheetId: "sheet-1", writes: [{index: 0, size: 72}]}], automaticRows: [row]}));
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "text"}]});
  const document = runtime.snapshot().document(); runtime.dispose(); return document;
}
it("owns, exports and reloads automatic minimums with their measured dimensions", async () => {
  const document = await fixture(); expect(document.results.automaticRows).toEqual([row]);
  const loaded = loadWorkbookRuntime(document, {}, () => {}); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().document()).toEqual(document);
  const resolver = vi.fn(input => {
    expect(input.automaticRows).toEqual([row]);
    return {updates: [{sheetId: "sheet-1", writes: [{index: 0, size: null}]}], automaticRows: []};
  });
  loaded.runtime.attachRowHeightResolver(resolver);
  expect((await loaded.runtime.refreshRowHeights().result).status).toBe("committed");
  expect(loaded.runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBeUndefined();
  expect(loaded.runtime.snapshot().document().results.automaticRows).toBeUndefined();
  expect(document.results.automaticRows).toEqual([row]); loaded.runtime.dispose();
});
it("records an equal manual size and rebases insertion without a measurement host", async () => {
  const document = await fixture(), loaded = loadWorkbookRuntime(document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  const insert = await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1});
  expect(insert.status).toBe("committed");
  expect(runtime.snapshot().document().results.automaticRows).toEqual([{...row, row: 1}]);
  const manual = await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 1, size: 72}]});
  if (manual.status !== "committed") throw Error("Expected manual intent to commit");
  expect(runtime.snapshot().document().results.automaticRows).toBeUndefined();
  await runtime.restore(manual.commit.history, "undo");
  expect(runtime.snapshot().document().results.automaticRows).toEqual([{...row, row: 1}]); runtime.dispose();
});
it.each([{...row, size: 52}, {...row, baseSize: 80}, {...row, sheetId: "missing"}, {...row, row: -1}, {...row, baseSize: NaN}])("rejects inconsistent saved provenance %j", async invalid => {
  const document = await fixture();
  expect(loadWorkbookRuntime({...document, results: {...document.results, automaticRows: [invalid]}}, {}, () => {}).status).toBe("rejected");
});
it("rejects duplicate rows and accessors without invoking them", async () => {
  const document = await fixture(), getter = vi.fn(() => row);
  expect(validateWorkbookDocument({...document, results: {...document.results, automaticRows: [row, row]}}, {}).status).toBe("rejected");
  const rows = [row]; Object.defineProperty(rows, "0", {get: getter});
  expect(validateWorkbookDocument({...document, results: {...document.results, automaticRows: rows}}, {}).status).toBe("rejected");
  expect(getter).not.toHaveBeenCalled();
});

it("forgets deleted automatic rows without transferring their minimum to a replacement row", async () => {
  const loaded = loadWorkbookRuntime(await fixture(), {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, before = runtime.snapshot().document();
  const result = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 0, count: 1},
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1},
    {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 72}]},
  ]});
  if (result.status !== "committed") throw Error("Expected structural batch");
  expect(runtime.snapshot().document().results.automaticRows).toBeUndefined();
  expect(runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBe(72);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  runtime.dispose();
});

it("adopts an equal automatic height before a later batch insertion without a host", async () => {
  const loaded = loadWorkbookRuntime(await fixture(), {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 72}]},
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1},
  ]})).status).toBe("committed");
  expect(runtime.snapshot().document().results.automaticRows).toBeUndefined();
  expect(runtime.snapshot().sheet("sheet-1").rowHeights[1]).toBe(72); runtime.dispose();
});

it.each([false, true])("copies current automatic minima after preceding batch changes (manual=%j)", async manual => {
  const loaded = loadWorkbookRuntime(await fixture(), {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, before = runtime.snapshot().document();
  const result = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1},
    ...(manual ? [{kind: "sheet.setDimensions" as const, sheetId: "sheet-1", axis: "row" as const, writes: [{index: 1, size: 72}]}] : []),
    {kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null},
    {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: 0, count: 1},
  ]});
  if (result.status !== "committed") throw Error("Expected copy batch");
  const copied = runtime.snapshot().document();
  expect(copied.results.automaticRows).toEqual(manual ? undefined : [{...row, row: 1}, {...row, sheetId: "sheet-2", row: 2}]);
  expect(copied.sheets["sheet-2"].rowHeights[2]).toBe(72);
  const reopened = loadWorkbookRuntime(copied, {}, () => {});
  expect(reopened.status).toBe("loaded"); if (reopened.status === "loaded") reopened.runtime.dispose();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(copied);
  await runtime.execute({kind: "sheet.delete", sheetId: "sheet-1"});
  expect(runtime.snapshot().document().results.automaticRows).toEqual(manual ? undefined : [{...row, sheetId: "sheet-2", row: 2}]);
  runtime.dispose();
});


it("validates automatic expansion against the worksheet default and reloads it losslessly", () => {
  const seed = createWorkbookRuntime({}, () => {}), document = seed.snapshot().document(); seed.dispose();
  const makeDocument = (defaultRowHeight: number | undefined, size: number) => ({...document,
    sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"],
      ...(defaultRowHeight === undefined ? {} : {defaultRowHeight}), rowHeights: {0: size}}},
    results: {...document.results, automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size}]},
  });
  const accepted = makeDocument(17, 20), loaded = loadWorkbookRuntime(accepted, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().document()).toEqual(accepted);
  expect(loaded.runtime.snapshot().sheet("sheet-1").defaultRowHeight).toBe(17);
  loaded.runtime.dispose();
  expect(loadWorkbookRuntime(makeDocument(undefined, 20), {}, () => {}).status).toBe("rejected");
  expect(loadWorkbookRuntime(makeDocument(17, 17), {}, () => {}).status).toBe("rejected");
});

it("resolves absent defaults and preserves explicit defaults through native load, duplication and structure", async () => {
  const seed = createWorkbookRuntime({}, () => {});
  expect(seed.snapshot().sheet("sheet-1").defaultRowHeight).toBe(24);
  const document = seed.snapshot().document(); seed.dispose();
  expect(document.sheets["sheet-1"].defaultRowHeight).toBeUndefined();
  for (const defaultRowHeight of [17, 24]) {
    const saved = {...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"], defaultRowHeight}}};
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(saved)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    const runtime = loaded.runtime;
    expect(runtime.snapshot().document()).toEqual(saved);
    expect((await runtime.execute({kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null})).status).toBe("committed");
    expect(runtime.snapshot().sheets).toHaveLength(2);
    expect(runtime.snapshot().sheet("sheet-2").defaultRowHeight).toBe(defaultRowHeight);
    expect(runtime.snapshot().document().sheets["sheet-2"].defaultRowHeight).toBe(defaultRowHeight);
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 3})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 40}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: null}]})).status).toBe("committed");
    expect(runtime.snapshot().sheet("sheet-1").rowHeights).toEqual({});
    expect(runtime.snapshot().sheet("sheet-1").defaultRowHeight).toBe(defaultRowHeight);
    runtime.dispose();
  }
});


it("keeps authored row defaults on their sheets during range copy and move", async () => {
  expect({ownership: SHEET_FIELD_OWNERSHIP.defaultRowHeight, transfer: RANGE_TRANSFER_SHEET_FIELD_POLICY.defaultRowHeight,
    referenceMove: REFERENCE_MOVE_SHEET_FIELD_POLICY.defaultRowHeight}).toEqual({ownership: "authored", transfer: "exclude", referenceMove: "preserve"});
  const seed = createWorkbookRuntime({}, () => {}), document = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime({...document, sheets: {...document.sheets,
    "sheet-1": {...document.sheets["sheet-1"], defaultRowHeight: 17}}}, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Target"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "value"}]})).status).toBe("committed");
    for (const [kind, row] of [["range.copy", 1], ["range.move", 2]] as const) {
      expect((await runtime.execute({kind, sourceSheetId: "sheet-1", targetSheetId: "sheet-2",
        sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row, col: 0}})).status).toBe("committed");
      const snapshot = runtime.snapshot();
      expect(snapshot.sheets.map(sheet => snapshot.sheet(sheet.id).defaultRowHeight)).toEqual([17, 24]);
      expect(snapshot.sheets.map(sheet => snapshot.document().sheets[sheet.id].defaultRowHeight)).toEqual([17, undefined]);
      expect(snapshot.cell("sheet-2", {row, col: 0})?.value).toBe("value");
      expect(snapshot.sheet("sheet-2").rowHeights).toEqual({});
    }
  } finally {runtime.dispose();}
});
