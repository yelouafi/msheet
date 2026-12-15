import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {prepareDocumentAuthoredCells, planDocumentAuthoredCells} from "../features/document-authored-cells";
import {prepareDocumentCalculatedCells} from "../features/document-calculated-cells";
import {prepareDocumentCellRecords} from "../features/document-cell-records";
import {decodeDocumentContent} from "../model/document-content";
import {decodeDocumentValue} from "../model/document-value";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS, type CalculationBudget} from "../model/calculation-limits";
import {CellEditor, readStoredCell, storedCells, storedCellFieldsInRange, type CellStore} from "../internal/cell-store";
import {readDataField} from "../internal/cell-field";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime, prepareWorkbookLoad, startLoadWorkbookRuntime} from "../index";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";

const grid = {rows: 192, cols: 4}, limits = DEFAULT_CALCULATION_LIMITS;
const budget = () => createCalculationBudget(limits);
const longText = "text with unicode é and line\nbreak ".repeat(512);
function entries<T>(cells: CellStore<T>) {return [...storedCells(cells)].sort((a, b) => a[0] - b[0] || a[1] - b[1]);}
function present<T>(cells: CellStore<T>, row: number, col: number) {
  const read = readStoredCell(cells, row, col);
  if (!read.present) throw Error(`Missing ${row}:${col}`);
  return read.value;
}

it.each(["sparse", "dense", "mixed"])("loads %s records across occupancy and block boundaries with identical logical reads", shape => {
  const rows = shape !== "sparse" ? Array.from({length: 130}, (_, row) => row) : [0, 31, 32, 63, 64, 95, 96, 127, 128];
  const authored: {row: number; col: number; data: AuthoredCell}[] = [];
  const results: {row: number; col: number; data: CalculatedCell}[] = [];
  const values = [null, false, true, "", longText, {kind: "number" as const, value: 17.25},
    {kind: "number" as const, value: 0}, {kind: "error" as const, type: ErrorType.REF},
    {kind: "error" as const, type: ErrorType.VALUE, message: ""}];
  for (const col of [0, 2]) for (const [index, row] of rows.entries()) {
    const data: AuthoredCell = shape === "mixed" && row === 31
      ? {content: {kind: "formula", formula: "=1"}, format: {bold: true}, note: {author: "A", text: longText}, hyperlink: {kind: "external", target: "https://example.com"}}
      : shape === "mixed" && row === 96
        ? {content: {kind: "literal", input: "12.50%", value: {kind: "number", value: 0.125}, source: {kind: "number", fractionDigits: 2, isPercent: true}}}
        : {content: {kind: "formula", formula: row === 32 ? "=1+" : row === 63 ? `="${longText}"` : `=${row}+${col}`}};
    authored.push({row, col, data});
    results.push({row, col, data: {value: values[index % values.length], ...(shape === "mixed" && row === 31
      ? {spill: {kind: "anchor" as const, height: 2, width: 1}} : shape === "mixed" && row === 32
        ? {spill: {kind: "child" as const, anchor: {row: 31, col}}} : {})}});
  }
  const cells = prepareDocumentAuthoredCells(authored, grid, budget());
  const calculated = prepareDocumentCalculatedCells(results, grid, limits, budget());
  expect(entries(cells)).toEqual(authored.map(({row, col, data}) => [row, col, data]).sort((a, b) => Number(a[0]) - Number(b[0]) || Number(a[1]) - Number(b[1])));
  expect(entries(calculated)).toEqual(results.map(({row, col, data}) => [row, col, data]).sort((a, b) => Number(a[0]) - Number(b[0]) || Number(a[1]) - Number(b[1])));
  for (const [store, records, paths] of [
    [cells, authored, [["content", "kind"], ["content", "formula"], ["content", "value", "value"], ["format", "bold"], ["note", "text"]]],
    [calculated, results, [["value"], ["value", "kind"], ["value", "value"], ["value", "type"], ["value", "message"], ["spill", "kind"]]],
  ] as const) {
    const reads = [...storedCellFieldsInRange<unknown>(store, 0, 0, 191, 3)];
    expect(reads).toHaveLength(records.length);
    for (const [row, col, read] of reads) {
      const record = records.find(record => record.row === row && record.col === col)!;
      for (const path of paths) expect(read(path)).toBe(readDataField(record.data, path));
    }
  }
  // Both the small reference-block and packed-block reads preserve identities.
  const held = present(cells, 31, 0), content = held.content;
  expect(present(cells, 31, 0)).toBe(held);
  expect(present(cells, 31, 0).content).toBe(content);
  const edit = new CellEditor(cells, new PackedCellCodec<AuthoredCell>());
  edit.set(31, 0, held);
  expect(edit.finish().cells).toBe(cells);
  const change = new CellEditor(cells, new PackedCellCodec<AuthoredCell>());
  change.set(31, 0, {content: {kind: "formula", formula: "=999"}});
  const changed = change.finish().cells;
  expect(present(changed, 31, 0)).toEqual({content: {kind: "formula", formula: "=999"}});
  expect(present(cells, 31, 0)).toBe(held);
  expect(held.content).toBe(content);
  expect(entries(cells)).toHaveLength(authored.length);
});

it("normalizes scalar fields and absent optionals, including null-prototype records, without retaining caller data", () => {
  const plain = <T extends object>(value: T): T => Object.assign(Object.create(null), value);
  const authored = [{row: 0, col: 0, data: plain({content: plain({kind: "formula", formula: "=1+"}), format: undefined, note: undefined, hyperlink: undefined, commentThread: undefined})}];
  const source = [
    {row: 0, col: 0, data: plain({value: plain({kind: "number", value: -0}), spill: undefined})},
    {row: 31, col: 0, data: {value: {kind: "error", type: ErrorType.REF, message: undefined}}},
    {row: 32, col: 0, data: {value: {kind: "error", type: ErrorType.REF, message: ""}}},
  ];
  const cells = prepareDocumentAuthoredCells(authored, grid, budget()), calculated = prepareDocumentCalculatedCells(source, grid, limits, budget());
  expect(present(cells, 0, 0)).toEqual({content: {kind: "formula", formula: "=1+"}});
  expect(present(calculated, 0, 0)).toEqual({value: {kind: "number", value: 0}});
  expect(Object.is((present(calculated, 0, 0).value as {value: number}).value, -0)).toBe(false);
  expect(Object.keys(present(calculated, 31, 0).value as object)).toEqual(["kind", "type"]);
  expect(present(calculated, 32, 0)).toEqual({value: {kind: "error", type: ErrorType.REF, message: ""}});
  authored[0].data.content.formula = "=999";
  (source[0].data.value as {value: number}).value = 99;
  expect(present(cells, 0, 0)).toEqual({content: {kind: "formula", formula: "=1+"}});
  expect(present(calculated, 0, 0)).toEqual({value: {kind: "number", value: 0}});
});

it("preserves every error type with absent, undefined, empty and distinct messages in small and large blocks", () => {
  const cases = Object.values(ErrorType).flatMap(type => [
    {value: {kind: "error" as const, type}},
    {value: {kind: "error" as const, type, message: undefined}},
    {value: {kind: "error" as const, type, message: ""}},
    {value: {kind: "error" as const, type, message: `details for ${type}`}},
  ]);
  for (const group of [...cases.map(data => [data]), cases]) {
    const records = group.map((data, row) => ({row, col: 0, data}));
    const cells = prepareDocumentCalculatedCells(records, grid, limits, budget());
    expect(entries(cells)).toHaveLength(group.length);
    for (const {row, data} of records) {
      expect(present(cells, row, 0)).toEqual({value: {kind: "error", type: data.value.type,
        ...(data.value.message === undefined ? {} : {message: data.value.message})}});
    }
  }
});

it("retains generic comment graphs beside common records", () => {
  const person = "11111111-1111-4111-8111-111111111111", comment = "22222222-2222-4222-8222-222222222222";
  const thread = {persons: [{id: person, displayName: "Author"}], comments: [{id: comment, personId: person, createdAt: "2026-10-15T00:00:00.000Z", text: "kept", done: false}]};
  const records = Array.from({length: 64}, (_, row) => ({row, col: 0, data: {content: {kind: "formula", formula: "=1"}, ...(row === 32 ? {commentThread: thread} : {})}}));
  const cells = prepareDocumentAuthoredCells(records, grid, budget()), held = present(cells, 32, 0);
  expect(held.commentThread).toEqual(thread);
  thread.comments[0].text = "changed";
  expect(held.commentThread?.comments[0].text).toBe("kept");
  expect(present(cells, 32, 0).commentThread).toBe(held.commentThread);
});

it.each([
  {content: {kind: "formula", formula: "1"}},
  {content: {kind: "formula", formula: undefined}},
  {content: {kind: "formula", formula: "=1", input: undefined}},
  {content: {kind: "formula", formula: "=1", extra: true}},
  {content: {kind: "formula", formula: "=1"}, extra: undefined},
  {content: {kind: "formula", formula: "=1"}, format: null},
])("rejects invalid or extra authored fields: %j", data => {
  expect(() => prepareDocumentAuthoredCells([{row: 0, col: 0, data}], grid, budget())).toThrow(TypeError);
});

it.each([undefined, 1, {kind: "number", value: Infinity}, {kind: "number", value: NaN},
  {kind: "number", value: "1"}, {kind: "number", value: 1, message: undefined},
  {kind: "error", type: "#UNKNOWN!"}, {kind: "error", type: ErrorType.REF, message: null},
  {kind: "error", type: ErrorType.REF, value: undefined}])("rejects invalid scalar fields: %j", value => {
  expect(() => prepareDocumentCalculatedCells([{row: 0, col: 0, data: {value}}], grid, limits, budget())).toThrow(TypeError);
});

it("rejects sparse, duplicate, outside and extra records equally on both construction paths", () => {
  for (const calculated of [false, true]) {
    const data = calculated ? {value: null} : {content: {kind: "formula", formula: "=1"}};
    const prepare = (input: unknown) => calculated ? prepareDocumentCalculatedCells(input, grid, limits, budget()) : prepareDocumentAuthoredCells(input, grid, budget());
    const valid = {row: 0, col: 0, data};
    expect(() => prepare([valid, valid])).toThrow("Duplicate");
    expect(() => prepare([valid, , valid])).toThrow("Invalid document cell record");
    expect(() => prepare([{...valid, row: 192}])).toThrow("outside");
    expect(() => prepare([{...valid, col: -1}])).toThrow("outside");
    expect(() => prepare([{...valid, extra: undefined}])).toThrow("fields only");
    expect(() => prepare([{...valid, data: {...data, extra: undefined}}])).toThrow("Invalid document record field");
    const accessor = Object.defineProperty({...valid}, "data", {get: () => data});
    expect(() => prepare([accessor])).toThrow("fields only");
    const nested = calculated
      ? {value: Object.defineProperty({kind: "number"}, "value", {get: () => 1})}
      : {content: Object.defineProperty({kind: "formula"}, "formula", {get: () => "=1"})};
    expect(() => prepare([{...valid, data: nested}])).toThrow(TypeError);
    const frozenInvalid = calculated ? {value: Object.freeze({kind: "number", value: Infinity})}
      : {content: Object.freeze({kind: "formula", formula: "1"})};
    expect(() => prepare([{...valid, data: frozenInvalid}])).toThrow(TypeError);
  }
});

it("keeps charge order and low-limit failure equivalent to ordinary logical construction", () => {
  const records = Array.from({length: 65}, (_, row) => ({row, col: 0, data: {content: {kind: "formula", formula: "=1"}}}));
  const saved = records.map(({row, col}) => ({row, col, data: {value: {kind: "number", value: row}}}));
  for (const calculated of [false, true]) for (const maxMaterializedCells of [1, 64, 65]) for (const maxCellReads of [1, 64, 65]) {
    const run = (direct: boolean) => {
      const meter = createCalculationBudget({...limits, maxMaterializedCells, maxCellReads});
      const charges: [string, number][] = [];
      const traced: CalculationBudget = {remaining: meter.remaining, charge: (limit, amount) => {charges.push([limit, amount]); meter.charge(limit, amount);}};
      let result: unknown;
      try {
        result = calculated
          ? entries(direct ? prepareDocumentCalculatedCells(saved, grid, limits, traced, {topology: "claims"})
            : prepareDocumentCellRecords<CalculatedCell>(saved, grid, input => ({value: decodeDocumentValue((input as CalculatedCell).value)}), traced))
          : entries(direct ? prepareDocumentAuthoredCells(records, grid, traced)
            : prepareDocumentCellRecords<AuthoredCell>(records, grid, input => ({content: decodeDocumentContent((input as AuthoredCell).content)}), traced));
      }
      catch (error) {result = (error as Error).message;}
      return {charges, result};
    };
    expect(run(true)).toEqual(run(false));
  }

});

it("discards cancelled private preparation and a cooperative load without publishing", async () => {
  const records = Array.from({length: 130}, (_, row) => ({row, col: 0, data: {content: {kind: "formula", formula: "=1"}}}));
  const plan = planDocumentAuthoredCells(records, grid, budget());
  for (let step = 0; step < 35; step++) expect(plan.next().done).toBe(false);
  plan.return(null);
  expect(plan.next()).toEqual({done: true, value: undefined});
  const original = new WorkbookRuntime(grid, () => {});
  try {
    expect((await original.execute({kind: "cells.write", sheetId: "sheet-1", writes: records.map(({row, col}) => ({row, col, input: "=1"}))})).status).toBe("committed");
    const before = original.read(), document = original.snapshot().document();
    let cancel: (() => void) | undefined;
    const load = startLoadWorkbookRuntime(document, {preparationScheduler: async () => {cancel?.();}}, () => {});
    cancel = load.cancel;
    expect(await load.result).toEqual({status: "rejected", code: "loadCancelled", message: "Workbook loading was cancelled."});
    expect(original.read()).toBe(before);
    expect(original.snapshot().document()).toEqual(document);
  } finally {original.dispose();}
});

it("loads, edits, undoes, redoes and strictly reopens while retaining old roots and nested reads", async () => {
  const source = new WorkbookRuntime(grid, () => {});
  let loaded: ReturnType<typeof WorkbookRuntime.fromPreparedLoad> | undefined;
  try {
    const writes = Array.from({length: 130}, (_, row) => ({row, col: 0, input: `=${row}+1`}));
    writes.push({row: 0, col: 1, input: "=A1+2"}, {row: 31, col: 2, input: "=1+"}, {row: 32, col: 2, input: "=1/0"}, {row: 63, col: 2, input: `="${longText}"`});
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
    const input = JSON.parse(JSON.stringify(source.snapshot().document()));
    const prepared = prepareWorkbookLoad(input, {resultAgreement: "strict"});
    if (prepared.status !== "prepared") throw Error(prepared.message);
    input.sheets["sheet-1"].cells[0].data.content.formula = "=999";
    input.results.cells["sheet-1"][0].data.value.value = 999;
    loaded = WorkbookRuntime.fromPreparedLoad(prepared.prepared, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.status);
    expect(loaded.report.changedCells).toBe(0);
    const runtime = loaded.runtime, before = runtime.read(), snapshot = runtime.snapshot(), document = snapshot.document();
    const oldCells = before.state.document.sheets["sheet-1"].cells, held = present(oldCells, 0, 0), nested = held.content;
    expect(held).toEqual({content: {kind: "formula", formula: "=0+1"}});
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=0+1"}]})).status).toBe("unchanged");
    expect(runtime.read()).toBe(before);
    const edit = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=10"}]});
    if (edit.status !== "committed") throw Error(edit.status);
    const after = runtime.read(), changed = runtime.snapshot().document();
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 12});
    await runtime.restore(edit.commit.history, "undo");
    expect(runtime.read().state).toBe(before.state);
    expect(runtime.snapshot().document()).toEqual(document);
    await runtime.restore(edit.commit.history, "redo");
    expect(runtime.read().state).toBe(after.state);
    expect(runtime.snapshot().document()).toEqual(changed);
    expect(present(oldCells, 0, 0)).toBe(held);
    expect(held.content).toBe(nested);
    expect(snapshot.document()).toEqual(document);
    const reopened = loadWorkbookRuntime(changed, {resultAgreement: "strict"}, () => {});
    if (reopened.status !== "loaded") throw Error(reopened.message);
    try {
      expect(reopened.report.changedCells).toBe(0);
      expect(reopened.runtime.snapshot().document()).toEqual(changed);
      expect(reopened.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 12});
    } finally {reopened.runtime.dispose();}
  } finally {if (loaded?.status === "loaded") loaded.runtime.dispose(); source.dispose();}
});
