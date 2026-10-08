import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { DEFAULT_WORKSHEET_PRINT_SETTINGS } from "@msheet/core/print-settings";
import { decodeDocumentSheets } from "../decode-document-sheets";
import { storedCells } from "../internal/cell-store";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

// Keep the sheet-wide aggregation boundary cheap to exercise; individual-thread
// decoding still validates the real UUID/author/reply structure.
vi.mock("@msheet/core/threaded-comments", async importOriginal => ({
  ...await importOriginal<typeof import("@msheet/core/threaded-comments")>(), MAX_THREADED_COMMENTS_PER_SHEET: 2,
}));

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const range = {start: {row: 1, col: 0}, end: {row: 4, col: 1}};
const sheet = (id = "s", name = "Sheet") => ({id, name, gridRows: 10, gridCols: 10, cells: [], borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}});

it("decodes a real multi-sheet export with exact cells, borders and durable metadata", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "42"}, {row: 1, col: 0, input: "=A1*2"}]})).status).toBe("committed");
  await runtime.execute({kind: "sheet.create", name: "Other", index: 0});
  for (const sheetId of ["sheet-1", "sheet-2"]) {
    expect((await runtime.execute({kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "right", style: {color: "#ff0000"}}]})).status).toBe("committed");
  }
  const source = runtime.snapshot().document();
  const decoded = decodeDocumentSheets(JSON.parse(JSON.stringify(source.sheets)), source.sheetOrder, null, budget());
  expect(decoded.sheetOrder).toEqual(source.sheetOrder);
  let maxOrder = 0;
  for (const id of source.sheetOrder) {
    const {cells, ...metadata} = decoded.sheets[id];
    const {cells: sourceCells, ...sourceMetadata} = source.sheets[id];
    expect(metadata).toMatchObject(sourceMetadata);
    expect([...storedCells(cells)].map(([row, col, data]) => ({row, col, data}))).toEqual(sourceCells);
    for (const edge of Object.values(metadata.borderEdges)) maxOrder = Math.max(maxOrder, edge.start?.order ?? 0, edge.end?.order ?? 0);
  }
  expect(decoded.nextBorderOrder).toBe(maxOrder + 1);
});

it("composes every optional worksheet payload without dropping metadata", () => {
  const input = {...sheet(), visibility: "visible", showGridlines: false, tabColor: "#aabbcc", frozenRows: 1, frozenColumns: 2,
    hiddenRows: {8: false}, hiddenColumns: {9: true}, columnWidths: {2: 0}, rowHeights: {3: 12.5},
    rowGroups: [{id: "rows", start: 1, end: 3, collapsed: true}], columnGroups: [{id: "cols", start: 0, end: 2, collapsed: false}],
    merges: {"5,5": {start: {row: 5, col: 5}, end: {row: 6, col: 6}}},
    filters: {default: {range, criteria: {0: {type: "blank"}}, hasHeaders: true, hasTotals: false}},
    conditionalFormats: [{id: "cf", priority: 0, ranges: [range], condition: {type: "blank", operator: "blank"}, format: {bold: true}}],
    dataValidationRules: [{id: "dv", ranges: [range], condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}],
    protection: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}, printSettings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS},
  };
  const decoded = decodeDocumentSheets({s: input}, ["s"], null, budget()).sheets.s;
  const {cells: _cells, ...metadata} = input;
  expect(decoded).toMatchObject(metadata);
  input.hiddenColumns[9] = false; input.dataValidationRules[0].allowBlank = true;
  expect(decoded.hiddenColumns?.[9]).toBe(true); expect(decoded.dataValidationRules?.[0].allowBlank).toBe(false);
  expect(Object.isFrozen(decoded)).toBe(true);
});

it("rejects late-sheet failures and missing required stores without changing the source runtime", () => {
  const runtime = createWorkbookRuntime({}, () => {}), snapshot = runtime.snapshot();
  const source = {s: sheet(), t: {...sheet("t", "Other"), printSettings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, printGridlines: null}}};
  expect(() => decodeDocumentSheets(source, ["s", "t"], null, budget())).toThrow(TypeError);
  expect(runtime.snapshot()).toBe(snapshot);
  for (const field of ["cells", "borderEdges", "merges", "columnWidths", "rowHeights"]) {
    expect(() => decodeDocumentSheets({s: {...sheet(), [field]: undefined}}, ["s"], null, budget())).toThrow(TypeError);
  }
  expect(decodeDocumentSheets({s: sheet()}, ["s"], null, budget()).sheetOrder).toEqual(["s"]);
});

it("shares one resource budget across sheets and rejects catalog or nested getters", () => {
  const input = {s: {...sheet(), cells: [{row: 0, col: 0, data: {content: {kind: "literal", input: "x", value: "x"}}}]},
    t: {...sheet("t", "Other"), cells: [{row: 0, col: 0, data: {content: {kind: "literal", input: "y", value: "y"}}}]}};
  expect(() => decodeDocumentSheets(input, ["s", "t"], null, budget({maxCellReads: 3}))).toThrow("maxCellReads");
  const getter = vi.fn(() => ({})), invalid = {...sheet()};
  Object.defineProperty(invalid, "rowHeights", {get: getter});
  expect(() => decodeDocumentSheets({s: invalid}, ["s"], null, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
});

it("enforces the comment limit across cells while resetting it for each sheet", () => {
  const id = (n: number) => `aaaaaaaa-0000-0000-0000-${String(n).padStart(12, "0")}`;
  const cells = [0, 1, 2].map(row => ({row, col: 0, data: {content: {kind: "literal", input: "", value: null},
    commentThread: {persons: [{id: id(1), displayName: "Author"}],
      comments: [{id: id(row + 2), personId: id(1), createdAt: "2026-01-01T00:00:00.000Z", text: "Comment"}]}}}));
  expect(() => decodeDocumentSheets({s: {...sheet(), cells}}, ["s"], null, budget())).toThrow("worksheet comment limit");
  const decoded = decodeDocumentSheets({s: {...sheet(), cells: cells.slice(0, 2)}, t: {...sheet("t", "Other"), cells: cells.slice(0, 2)}}, ["s", "t"], null, budget());
  expect(decoded.sheetOrder).toEqual(["s", "t"]);
});
