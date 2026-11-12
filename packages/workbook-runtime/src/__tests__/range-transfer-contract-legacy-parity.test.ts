import {expect, expectTypeOf, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";
import {exportWorkbookRangeDocument, importWorkbookRangeDocument, type WorkbookRangeDocument} from "../workbook-range-document";
import type {AuthoredSheet, AuthoredWorkbook} from "../model/workbook";
import {RANGE_TRANSFER_SHEET_FIELD_POLICY, RANGE_TRANSFER_DOCUMENT_FIELD_POLICY, RANGE_OPERATION_POLICY, type RangeTransferField, type RangeTransferSheetStores} from "../range-transfer-contract";
import type {CapturedRangeCopySource} from "../range-copy-source";
const sheetId = "sheet-1", one = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
async function fixture(numeric = false) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});};
  await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: numeric ? "3" : "A"}]});
  await commit({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, note: {author: "Author", text: "source"}}]});
  await commit({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]});
  await commit({kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "top", style: {color: "#112233", lineStyle: "dashed", width: 2}}]});
  await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [one], condition: {type: "text", operator: "contains", value: "A"}, format: {bold: true}}});
  await commit({kind: "dataValidation.create", sheetId, definition: {ranges: [one], condition: {kind: "list", source: {kind: "literal", values: numeric ? ["3", "4"] : ["A", "B"]}}, invalidBehavior: "reject", allowBlank: true}});
  await commit({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 120}]});
  return {runtime, commit};
}
it("accepts omitted border sides through range import and rejects malformed contributions", async () => {
  const f = await fixture(), raw = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(f.runtime.snapshot().captureRange(sheetId, one))));
  const edge = {start: {style: {color: "#ff0000", width: 2, lineStyle: "dashed"}, order: 1}, end: undefined};
  raw.sheet.borderEdges = {"v:1:0": edge};
  expect(() => importWorkbookRangeDocument(raw)).not.toThrow();
  expect(() => importWorkbookRangeDocument(JSON.parse(JSON.stringify(raw)))).not.toThrow();
  for (const invalid of [{...edge, end: null}, {...edge, extra: true}, {...edge, start: {...edge.start, style: {...edge.start.style, width: "2"}}}])
    expect(() => importWorkbookRangeDocument({...raw, sheet: {...raw.sheet, borderEdges: {"v:1:0": invalid}}})).toThrow();
});
it("classifies every authored sheet and document field and derives finite and axis-only transferable stores", () => {
  expectTypeOf<keyof typeof RANGE_TRANSFER_SHEET_FIELD_POLICY>().toEqualTypeOf<keyof AuthoredSheet>();
  expectTypeOf<keyof typeof RANGE_TRANSFER_DOCUMENT_FIELD_POLICY>().toEqualTypeOf<keyof AuthoredWorkbook>();
  expectTypeOf<keyof typeof RANGE_OPERATION_POLICY>().toEqualTypeOf<"transfer" | "referenceMove" | "history">();
  expectTypeOf<RangeTransferField>().toEqualTypeOf<"cells" | "borderEdges" | "conditionalFormats" | "dataValidationRules" | "columnWidths" | "rowHeights" | "hiddenRows" | "hiddenColumns">();
  expectTypeOf<CapturedRangeCopySource["axisOutlines"]>().toEqualTypeOf<import("../features/whole-axis-outlines").CapturedAxisOutlines | undefined>();
  expectTypeOf<WorkbookRangeDocument["axisOutlines"]>().toEqualTypeOf<import("../features/whole-axis-outlines").CapturedAxisOutlines | undefined>();
  expectTypeOf<keyof RangeTransferSheetStores>().toEqualTypeOf<RangeTransferField>();
  expectTypeOf<Exclude<keyof CapturedRangeCopySource["sheet"], "id" | "name" | "gridRows" | "gridCols" | "merges">>().toEqualTypeOf<RangeTransferField>();
  expectTypeOf<Exclude<keyof WorkbookRangeDocument["sheet"], "id" | "name" | "gridRows" | "gridCols">>().toEqualTypeOf<RangeTransferField>();
  expect(Object.entries(RANGE_TRANSFER_SHEET_FIELD_POLICY).filter(([, policy]) => policy === "include").map(([field]) => field).sort())
    .toEqual(["borderEdges", "cells", "columnWidths", "conditionalFormats", "dataValidationRules"]);
  expect(Object.entries(RANGE_TRANSFER_SHEET_FIELD_POLICY).filter(([, policy]) => policy === "axis-only").map(([field]) => field).sort())
    .toEqual(["hiddenColumns", "hiddenRows", "rowHeights"]);
  expect(RANGE_OPERATION_POLICY.history).toBe("complete-version");
});
it("guards merged captures and separates spill values from transferable authored records", async () => {
  const f = await fixture();
  await f.commit({kind: "cells.merge", sheetId, range: {start: {row: 3, col: 0}, end: {row: 3, col: 1}}, mode: "all", coveredContent: "discard"});
  const before = f.runtime.snapshot();
  expect(RANGE_TRANSFER_SHEET_FIELD_POLICY.merges).toBe("guard");
  expect(() => before.captureRange(sheetId, {start: {row: 3, col: 0}, end: {row: 3, col: 1}})).toThrow(/merged/);
  expect(f.runtime.snapshot()).toBe(before);
  await f.commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 0, input: "=SEQUENCE(2)"}]});
  const captured = exportWorkbookRangeDocument(f.runtime.snapshot().captureRange(sheetId, {start: {row: 5, col: 0}, end: {row: 6, col: 0}}));
  expect(captured.sheet.cells.every(cell => !Object.hasOwn(cell.data, "spill"))).toBe(true);
  expect(captured.sheet.cells.find(cell => cell.row === 6)?.data.content).toEqual({kind: "literal", input: "", value: null});
  expect(captured.values).toContainEqual({row: 6, col: 0, data: {kind: "number", value: 2}});
});
it("changes exactly the original directly authored stores for clear and fill operations", async () => {
  for (const [operation, expected] of [
    ["clearContent", ["cells"]], ["clearFormatting", ["borderEdges", "cells", "conditionalFormats"]],
    ["clearAll", ["borderEdges", "cells", "conditionalFormats", "dataValidationRules"]],
    ["fillCopy", ["borderEdges", "cells", "conditionalFormats", "dataValidationRules"]],
    ["fillSeries", ["borderEdges", "cells", "conditionalFormats", "dataValidationRules"]],
  ] as const) {
    const f = await fixture(true), before = f.runtime.snapshot().document().sheets[sheetId];
    const command: WorkbookCommand = operation === "fillCopy" || operation === "fillSeries" ? {kind: "range.fill", sheetId,
      range: {start: one.start, end: {row: 1, col: 0}}, options: operation === "fillCopy" ? {kind: "copy", direction: "down"} : {kind: "series", direction: "down", seriesType: "number", step: 1}}
      : {kind: `cells.${operation}`, sheetId, ranges: [one]};
    await f.commit(command); const after = f.runtime.snapshot().document().sheets[sheetId];
    const keys = new Set([...Object.keys(before), ...Object.keys(after)]);
    expect([...keys].filter(key => JSON.stringify(before[key as keyof typeof before]) !== JSON.stringify(after[key as keyof typeof after])).sort(), operation).toEqual(expected);
  }
});
it("detaches every transferable store through export and import", async () => {
  const f = await fixture(), snapshot = f.runtime.snapshot(), range = {start: one.start, end: {row: 0, col: 1}};
  const original = exportWorkbookRangeDocument(snapshot.captureRange(sheetId, range));
  const caller = JSON.parse(JSON.stringify(original)), token = importWorkbookRangeDocument(caller);
  caller.sheet.cells[0].data.note.text = "clone"; caller.sheet.borderEdges["h:0:0"].end.style.color = "#ffffff";
  caller.sheet.conditionalFormats[0].ranges[0].start.row = 3;
  caller.sheet.dataValidationRules[0].condition.source.values[0] = "Changed"; caller.sheet.columnWidths[0] = 240;
  const imported = exportWorkbookRangeDocument(token);
  for (const payload of [original, imported]) {
    expect(payload.sheet.cells[0].data.note?.text).toBe("source"); expect(payload.sheet.borderEdges["h:0:0"].end?.style.color).toBe("#112233");
    expect(payload.sheet.conditionalFormats?.[0].ranges[0].start.row).toBe(0);
    expect(payload.sheet.dataValidationRules?.[0].condition).toMatchObject({kind: "list", source: {values: ["A", "B"]}});
    expect(payload.sheet.columnWidths?.[0]).toBe(120); expect(payload.sheet.columnWidths?.[1]).toBeUndefined();
  }
  expect(f.runtime.snapshot()).toBe(snapshot);
});
it("restores complete versions and rejects fabricated history rather than trusting effect hints", async () => {
  const f = await fixture(), before = f.runtime.snapshot();
  const result = await f.runtime.execute({kind: "cells.clearAll", sheetId, ranges: [one]});
  expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = f.runtime.snapshot();
  for (const effect of [{kind: "worksheet-fields", fields: ["cells", "gridRows"]}, {kind: "worksheet-fields", fields: ["cells", "borderEdges"]},
    {kind: "worksheet-fields", fields: ["futureRangeStore"]}, {kind: "worksheet-fields", fields: ["__proto__"]},
    {kind: "document-fields", fields: ["config"]}, {kind: "worksheet-fields", fields: "cells"}, {kind: "worksheet-fields", fields: []}, {kind: "unknown"}]) {
    expect((await f.runtime.restore(effect as unknown as typeof result.commit.history, "undo")).status).toBe("rejected");
    expect(f.runtime.snapshot()).toBe(after);
  }
  expect((await f.runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(f.runtime.snapshot().document()).toEqual(before.document());
  expect((await f.runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(f.runtime.snapshot().document()).toEqual(after.document());
});

it("keeps outlines in the portable top-level axis contract without transferring sheet group ids", async () => {
  const {runtime, commit} = await fixture();
  try {
    await commit({kind: "outline.create", sheetId, axis: "row", start: 2, end: 3, collapsed: true});
    const document = exportWorkbookRangeDocument(runtime.snapshot().captureRange(sheetId, {start: {row: 1, col: 0}, end: {row: 4, col: 16383}}));
    expect(document.axisOutlines).toEqual({rows: [{start: 2, end: 3, collapsed: true}]});
    expect(document.sheet).not.toHaveProperty("rowGroups");
    expect(exportWorkbookRangeDocument(importWorkbookRangeDocument(document)).axisOutlines).toEqual({rows: [{start: 2, end: 3, collapsed: true}]});
  } finally {runtime.dispose();}
});
