import {expect, it, vi} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {packAuthoredCellPages, planAuthoredCellPages, projectAuthoredCellPages} from "../authored-cell-pages";
import {PackedGraphCodec} from "../internal/packed-graph";
import {storedCells, CellEditor} from "../internal/cell-store";
import {createLoadBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {prepareDocumentAuthoredCells} from "../features/document-authored-cells";
import type {WorkbookDocumentCell} from "../workbook-document";
import {createWorkbookRuntime, prepareWorkbookLoad, preparedWorkbookLoadDocument, loadPreparedWorkbookRuntime, validateWorkbookDocument} from "../index";

const clone = <T>(value: T): T => JSON.parse(JSON.stringify(value));
const grid = {rows: Number.MAX_SAFE_INTEGER, cols: Number.MAX_SAFE_INTEGER};
const budget = () => createLoadBudget(resolveCalculationLimits());
function importPages(input: unknown) {
  const plan = planAuthoredCellPages(input, grid, budget()); let step = plan.next(); while (!step.done) step = plan.next(); return step.value;
}
function ordinaryCells(): WorkbookDocumentCell[] {
  const contents = [
    {kind: "formula", formula: "=sum(A1:A2) + 1"},
    {kind: "literal", input: "001.50", value: {kind: "number", value: 1.5}, source: {kind: "number", fractionDigits: 2, isPercent: false}},
    {kind: "literal", input: "50%", value: {kind: "number", value: 0.5}, source: {kind: "number", fractionDigits: 0, isPercent: true}},
    {kind: "literal", input: "2024-01-01", value: {kind: "number", value: 45292}, source: {kind: "temporal", temporalKind: "date"}},
    {kind: "literal", input: "12:00", value: {kind: "number", value: 0.5}, source: {kind: "temporal", temporalKind: "time"}},
    {kind: "literal", input: "date-time", value: {kind: "number", value: 45292.5}, source: {kind: "temporal", temporalKind: "date-time"}},
    {kind: "literal", input: "'123", value: "123", source: {kind: "text"}},
    {kind: "literal", input: "TRUE", value: true, source: {kind: "boolean"}},
    {kind: "literal", input: "FALSE", value: false},
    {kind: "literal", input: "", value: null},
    {kind: "literal", input: "#REF!", value: {kind: "error", type: "#REF!", message: "Exact error message"}},
    {kind: "literal", input: "", value: {kind: "number", value: 0.30000000000000004}},
  ];
  return [...contents, ...contents].map((content, row) => ({row, col: 0, data: {content}})) as WorkbookDocumentCell[];
}
it("adopts all common formula/literal/source templates without graph expansion, capture or repack", () => {
  const cells = ordinaryCells(), store = prepareDocumentAuthoredCells(cells, grid, budget());
  const read = vi.spyOn(PackedGraphCodec.prototype, "read"), capture = vi.spyOn(PackedGraphCodec.prototype, "capture"), repack = vi.spyOn(PackedGraphCodec.prototype, "packCaptured");
  let imported;
  try {
    const wire = projectAuthoredCellPages(store); expect(wire.pages).toHaveLength(1); expect(wire.templates.length).toBe(12);
    imported = importPages(wire);
    expect(read).not.toHaveBeenCalled(); expect(capture).not.toHaveBeenCalled(); expect(repack).not.toHaveBeenCalled();
    expect(projectAuthoredCellPages(imported)).toEqual(wire);
  } finally {vi.restoreAllMocks();}
  expect([...storedCells(imported)]).toEqual([...storedCells(store)]);
});
it("preserves sparse masks at bits0/31/32/63, band boundaries and high safe coordinates", () => {
  const cells = [0, 1, 2, 3, 4, 31, 32, 63, 64, Number.MAX_SAFE_INTEGER - 2].map(row => ({row, col: Number.MAX_SAFE_INTEGER - 2,
    data: {content: {kind: "formula" as const, formula: "=1"}}}));
  const wire = packAuthoredCellPages(cells), imported = importPages(wire);
  expect(wire.pages).toHaveLength(3);
  expect(wire.pages[0].slice(2, 4)).toEqual([2147483679, 2147483649]);
  expect([...storedCells(imported)].map(([row, col]) => [row, col]).sort((a, b) => a[0] - b[0])).toEqual(cells.map(({row, col}) => [row, col]));
  expect(projectAuthoredCellPages(imported)).toEqual(wire);
});
it("uses complete bounded validation for rich pages and reference pages below eight slots", () => {
  const data = {content: {kind: "literal" as const, input: "text", value: "text"}, format: {bold: true, bgColor: "#abc"},
    note: {author: "Author", text: "Exact note"}, commentThread: {
      persons: [{id: "aaaaaaaa-0000-0000-0000-000000000001", displayName: "Author"}],
      comments: [{id: "aaaaaaaa-0000-0000-0000-000000000002", personId: "aaaaaaaa-0000-0000-0000-000000000001", createdAt: "2026-01-01T00:00:00.000Z", text: "Comment"}],
    }, hyperlink: {kind: "external" as const, target: "https://example.com"}};
  const cells = Array.from({length: 9}, (_, row) => ({row, col: 0, data}));
  const sparse = packAuthoredCellPages(cells.slice(0, 4)); expect(sparse.pages).toHaveLength(1); expect(sparse.pages[0]).toHaveLength(5);
  const dense = packAuthoredCellPages(cells); expect(dense.pages).toHaveLength(1); expect(dense.pages[0]).toHaveLength(8);
  expect([...storedCells(importPages(dense))]).toEqual([...storedCells(prepareDocumentAuthoredCells(cells, grid, budget()))]);
  const invalid = clone(dense) as any; invalid.templates[0].nodes.find((node: any) => node.fields.some(([key]: any) => key === "target")).fields.push(["extra", [1, true]]);
  expect(() => importPages(invalid)).toThrow(TypeError);
});
it.each(["mask", "empty", "count", "duplicate", "outside", "template", "number length", "text length", "starts", "missing starts", "node index", "cycle", "field tag", "unused template", "formula", "literal source"])("rejects malformed page %s before returning a store", scenario => {
  const wire = clone(packAuthoredCellPages(ordinaryCells())) as any, page = wire.pages[0];
  if (scenario === "mask") page[2] = 2 ** 32;
  if (scenario === "empty") page[2] = page[3] = 0;
  if (scenario === "count") page[2] = 1;
  if (scenario === "duplicate") wire.pages.push(clone(page));
  if (scenario === "outside") page[0] = Number.MAX_SAFE_INTEGER;
  if (scenario === "template") page[4][0] = 999;
  if (scenario === "number length") page[5].pop();
  if (scenario === "text length") page[6].pop();
  if (scenario === "starts") page[7][0] = 1;
  if (scenario === "missing starts") page[7] = [];
  if (scenario === "node index") wire.templates[0].root = [4, 999];
  if (scenario === "cycle") wire.templates[0].nodes[1].fields.push(["loop", [4, 0]]);
  if (scenario === "field tag") wire.templates[0].root = [9, 0];
  if (scenario === "unused template") wire.templates.push(clone(wire.templates[0]));
  if (scenario === "formula") page[6][0] = "not a formula";
  if (scenario === "literal source") page[5][0] = -1;
  expect(() => importPages(wire)).toThrow(TypeError);
});
it("detaches DTO channels and preserves retained stores through ordinary copy-on-write edits", () => {
  const wire = clone(packAuthoredCellPages(ordinaryCells())) as any, before = importPages(wire), expected = [...storedCells(before)];
  wire.pages[0][5][0] = 999; wire.pages[0][6][0] = "=999"; wire.templates[0].root = [0];
  const editor = new CellEditor(before); editor.set(0, 0, {content: {kind: "formula", formula: "=2"}}); const after = editor.finish().cells;
  expect([...storedCells(before)]).toEqual(expected); expect([...storedCells(after)]).toHaveLength(24);
  expect([...storedCells(after)].find(([row]) => row === 0)?.[2].content).toEqual({kind: "formula", formula: "=2"});
  expect([...storedCells(before)]).toEqual(expected);
});
it("normalizes negative zero numeric channels as the logical document validator does", () => {
  const cells = Array.from({length: 8}, (_, row) => ({row, col: 0, data: {content: {kind: "literal" as const, input: "0", value: {kind: "number" as const, value: 0}}}}));
  const wire = clone(packAuthoredCellPages(cells)) as any; wire.pages[0][5][0] = -0;
  expect([...storedCells(importPages(wire))][0][2].content).toEqual(cells[0].data.content);
  expect(Object.is((projectAuthoredCellPages(importPages(wire)).pages[0] as any)[5][0], -0)).toBe(false);
});
it("keeps full-document validators on the array contract and supports opaque replay adoption with history", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 1}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 16}, (_, row) => ({row, col: 0, input: row % 2 ? "=A1+1" : "2"}))})).status).toBe("committed");
    const document = runtime.snapshot().document(), pages = packAuthoredCellPages(document.sheets["sheet-1"].cells);
    const altered = {...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"], cells: pages}}};
    expect(validateWorkbookDocument(altered)).toMatchObject({status: "rejected", code: "invalidDocument"});
    const {results, ...authored} = altered;
    const input = {kind: "authored-recalculation", authored, replay: {...results, cells: undefined, pivots: {}, spillClaims: {"sheet-1": []}}};
    delete (input.replay as any).cells;
    const prepared = prepareWorkbookLoad(input, {}); if (prepared.status !== "prepared") throw Error(prepared.message);
    expect(preparedWorkbookLoadDocument(prepared.prepared)).toEqual(document);
    const loaded = loadPreparedWorkbookRuntime(prepared.prepared, {}, error => {throw error;}); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const retained = loaded.runtime.snapshot(); const edit = await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}]}); expect(edit.status).toBe("committed"); if (edit.status !== "committed") throw Error("Edit did not commit");
      expect(retained.document()).toEqual(document);
      expect((await loaded.runtime.restore(edit.commit.history, "undo")).status).toBe("committed"); expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect((await loaded.runtime.restore(edit.commit.history, "redo")).status).toBe("committed"); expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 6});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("abandons a partially validated preparation without interpreting or publishing pages", () => {
  const wire = packAuthoredCellPages(ordinaryCells()), read = vi.spyOn(PackedGraphCodec.prototype, "read");
  try {
    const plan = planAuthoredCellPages(wire, grid, budget()); expect(plan.next().done).toBe(false);
    expect(plan.return(null)).toEqual({done: true, value: null}); expect(plan.next()).toEqual({done: true, value: undefined});
    expect(read).not.toHaveBeenCalled();
  } finally {read.mockRestore();}
  expect([...storedCells(importPages(wire))]).toHaveLength(24);
});

it("finishes structural validation of later pages before decoding a rich earlier page", () => {
  const cells = Array.from({length: 16}, (_, row) => ({row, col: 0, data: {content: {kind: "literal" as const, input: "x", value: "x"}, note: {author: "A", text: "Note"}}}));
  const wire = clone(packAuthoredCellPages(cells)) as any;
  wire.pages.push([Number.MAX_SAFE_INTEGER, 0, 1, 0, [cells[0].data]]);
  const read = vi.spyOn(PackedGraphCodec.prototype, "read");
  try {expect(() => importPages(wire)).toThrow(TypeError); expect(read).not.toHaveBeenCalled();}
  finally {read.mockRestore();}
});

it.each(["constant formula", "dynamic error type"])("rejects noncanonical string tags: %s", scenario => {
  const cells = Array.from({length: 8}, (_, row) => ({row, col: 0, data: scenario === "constant formula"
    ? {content: {kind: "formula" as const, formula: "=1"}}
    : {content: {kind: "literal" as const, input: "#REF!", value: {kind: "error" as const, type: ErrorType.REF}}}}));
  const wire = clone(packAuthoredCellPages(cells)) as any, template = wire.templates[0], page = wire.pages[0];
  if (scenario === "constant formula") {
    template.nodes[1].fields.find(([key]: any) => key === "formula")[1] = [1, "=1"];
    template.texts = 0; page[6] = [];
  } else {
    template.nodes[2].fields.find(([key]: any) => key === "type")[1] = [3, 1];
    template.texts = 2; page[6] = page[6].flatMap((input: string) => [input, "#REF!"]);
  }
  expect(() => importPages(wire)).toThrow(TypeError);
});

it("normalizes a small graph page into ordinary reference storage and canonical raw projection", () => {
  const wire = clone(packAuthoredCellPages(Array.from({length: 8}, (_, row) => ({row, col: 0, data: {content: {kind: "formula" as const, formula: "=1"}}})))) as any;
  wire.pages[0][2] = 1; wire.pages[0][6] = ["=1"];
  const imported = importPages(wire), canonical = projectAuthoredCellPages(imported);
  expect([...storedCells(imported)]).toEqual([[0, 0, {content: {kind: "formula", formula: "=1"}}]]);
  expect(canonical.pages).toHaveLength(1); expect(canonical.pages[0]).toHaveLength(5);
  expect(canonical.templates).toEqual([]);
});

it.each([1, 7, 8, 64])("groups ordinary records into identical private-store DTO and JSON at %i-cell thresholds", count => {
  const highBand = Math.floor((Number.MAX_SAFE_INTEGER - 2) / 64) - 1;
  const groups = [[31, 16], [16, 1], [0, 16], [Number.MAX_SAFE_INTEGER - 2, highBand], [16, 0], [0, 0]];
  const base = ordinaryCells();
  const input: WorkbookDocumentCell[] = groups.flatMap(([col, band], group) => Array.from({length: count}, (_, offset) => ({
    row: band * 64 + offset, col, data: group === 0 && offset === 0 ? {...base[1].data, commentThread: {
      persons: [{id: "aaaaaaaa-0000-0000-0000-000000000001", displayName: "Author", userId: undefined, providerId: undefined}],
      comments: [{id: "aaaaaaaa-0000-0000-0000-000000000002", personId: "aaaaaaaa-0000-0000-0000-000000000001",
        createdAt: "2026-01-01T00:00:00.000Z", text: "Sparse own undefined", parentId: undefined, done: undefined, mentions: undefined}],
    }} : base[(group + offset) % base.length].data,
  }))).reverse();
  const old = projectAuthoredCellPages(prepareDocumentAuthoredCells(input, grid, budget())), grouped = packAuthoredCellPages(input);
  expect(grouped.pages).toHaveLength(6); expect(grouped).toEqual(old); expect(JSON.stringify(grouped)).toBe(JSON.stringify(old));
  expect(grouped.pages.map(([col, band]) => [col, band])).toEqual([[0, 0], [0, 16], [16, 0], [16, 1], [Number.MAX_SAFE_INTEGER - 2, highBand], [31, 16]]);
  expect(grouped.pages[5]).toHaveLength(8);
  expect(projectAuthoredCellPages(importPages(grouped))).toEqual(old);
});
it.each([-1, 1.5, Number.MAX_SAFE_INTEGER + 1, Infinity, NaN])("rejects unsafe grouped coordinates %s", value => {
  const cell = ordinaryCells()[0];
  expect(() => packAuthoredCellPages([{...cell, row: value}])).toThrow(RangeError);
  expect(() => packAuthoredCellPages([{...cell, col: value}])).toThrow(RangeError);
});
it("rejects duplicate grouped offsets and detaches caller aliases from the finished DTO", () => {
  const cells = ordinaryCells(), wire = packAuthoredCellPages(cells), expected = JSON.stringify(wire);
  expect(() => packAuthoredCellPages([...cells, cells[0]])).toThrow("Duplicate document cell coordinate.");
  (cells[0].data.content as any).formula = "=999";
  expect(JSON.stringify(wire)).toBe(expected);
  expect([...storedCells(importPages(wire))]).toHaveLength(24);
  const invalid = {content: {kind: "formula", formula: "=1"}, bad: () => 1};
  expect(() => packAuthoredCellPages([{row: 0, col: 0, data: invalid as any}])).toThrow(TypeError);
});
