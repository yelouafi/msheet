import type {ConcreteCellFormat} from "@msheet/core/types";
import {SHEET_FIELD_OWNERSHIP} from "../model/field-ownership";
import {RANGE_TRANSFER_SHEET_FIELD_POLICY} from "../range-transfer-contract";
import {REFERENCE_MOVE_SHEET_FIELD_POLICY} from "../reference-move-document-contract";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

const sheetId = "sheet-1";
function document(): WorkbookDocument {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  const result = runtime.snapshot().document(); runtime.dispose();
  return JSON.parse(JSON.stringify(result));
}
function load(input: unknown, limits = {}) {
  const result = loadWorkbookRuntime(input, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: limits}, error => {throw error;});
  expect(result.status, result.status === "rejected" ? result.message : "loaded").toBe("loaded");
  if (result.status !== "loaded") throw Error(result.message);
  return result.runtime;
}

it("resolves authored records then rows then columns by whole replacement, including spill children", async () => {
  const input = document();
  input.sheets[sheetId].columnFormats = [{start: 3, end: 16383, format: {bgColor: "#ffffff"}}];
  input.sheets[sheetId].rowFormats = [{start: 5, end: 5, format: {bold: true}}];
  const runtime = load(input);
  try {
    const read = (row: number, col: number) => runtime.snapshot().format(sheetId, {row, col}).format;
    expect(read(0, 3)).toEqual({bgColor: {hex: "#ffffff"}, textColor: {hex: "#000000"}});
    expect(read(99, 25)?.bgColor).toEqual({hex: "#ffffff"});
    expect(read(0, 2)?.bgColor).toBeUndefined();
    expect(read(5, 3)).toEqual({bold: true, textColor: {hex: "#000000"}});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 3, input: "styled"}, {row: 1, col: 3, input: "value"}, {row: 2, col: 3, input: "=SEQUENCE(2)"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 3, format: {bold: true}}]})).status).toBe("committed");
    expect(read(0, 3)).toEqual({bgColor: {hex: "#ffffff"}, bold: true, textColor: {hex: "#000000"}});
    expect(read(1, 3)?.bgColor).toEqual({hex: "#ffffff"});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 2});
    expect(read(3, 3)?.bgColor).toEqual({hex: "#ffffff"});
    expect(runtime.snapshot().document().sheets[sheetId].columnFormats).toEqual([{start: 3, end: 16383, format: {bgColor: "#ffffff"}}]);
    expect(runtime.snapshot().sheet(sheetId).columns).toBe(26);
  } finally {runtime.dispose();}
});

it("composes conditional fill and bold patches over the axis base", async () => {
  const input = document();
  input.sheets[sheetId].columnFormats = [{start: 3, end: 16383, format: {bgColor: "#ffffff"}}];
  const runtime = load(input);
  try {
    const patches: {row: number; format: ConcreteCellFormat}[] = [{row: 0, format: {bgColor: "#ff0000"}}, {row: 1, format: {bold: true}}];
    for (const {row, format} of patches) {
      expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row, col: 3}, end: {row, col: 3}}], condition: {type: "formula", formula: "=1=1"}, format,
      }})).status).toBe("committed");
    }
    expect(runtime.snapshot().format(sheetId, {row: 0, col: 3}).format).toEqual({bgColor: {hex: "#ff0000"}, textColor: {hex: "#000000"}});
    expect(runtime.snapshot().format(sheetId, {row: 1, col: 3}).format).toEqual({bgColor: {hex: "#ffffff"}, bold: true, textColor: {hex: "#000000"}});
  } finally {runtime.dispose();}
});

it("preserves white axis fill across table banding and emphasis with conditional fill last", async () => {
  const input = document();
  input.sheets[sheetId].columnFormats = [{start: 3, end: 16383, format: {bgColor: "#ffffff"}}];
  input.tables = {"table-1": {id: "table-1", name: "Sales", sheetId, hasHeaders: false, showTotals: false,
    range: {start: {row: 0, col: 2}, end: {row: 4, col: 4}},
    columns: [{id: "c1", index: 0, name: "One"}, {id: "c2", index: 1, name: "Two"}, {id: "c3", index: 2, name: "Three"}],
    style: {showHeaderRow: true, showFilterButtons: true, bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: true}}};
  const runtime = load(input);
  try {
    const before = runtime.snapshot();
    expect(Object.keys(before.document().tables)).toEqual(["table-1"]);
    expect(before.document().sheets[sheetId].cells).toEqual([]);
    expect(before.format(sheetId, {row: 0, col: 2}).format).toEqual({bgColor: {hex: "#eef7fb"}, textColor: {hex: "#000000"}});
    expect(before.format(sheetId, {row: 0, col: 3}).format).toEqual({bgColor: {hex: "#ffffff"}, textColor: {hex: "#000000"}});
    expect(before.format(sheetId, {row: 0, col: 4}).format).toEqual({bgColor: {hex: "#ffffff"}, bold: true, textColor: {hex: "#000000"}});
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 4}, end: {row: 0, col: 4}}], condition: {type: "formula", formula: "=1=1"}, format: {bgColor: "#ff0000"},
    }})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].conditionalFormats).toHaveLength(1);
    expect(runtime.snapshot().format(sheetId, {row: 0, col: 4}).format).toEqual({bgColor: {hex: "#ff0000"}, bold: true, textColor: {hex: "#000000"}});
    expect(before.format(sheetId, {row: 0, col: 4}).format).toEqual({bgColor: {hex: "#ffffff"}, bold: true, textColor: {hex: "#000000"}});
  } finally {runtime.dispose();}
});

it.each(["rowFormats", "columnFormats"] as const)("reads s-1, s, e, e+1 at both %s boundaries", field => {
  const input = document(); input.sheets[sheetId][field] = [{start: 3, end: 6, format: {italic: true}}];
  const runtime = load(input);
  try {
    const values = [2, 3, 6, 7].map(index => runtime.snapshot().format(sheetId,
      field === "rowFormats" ? {row: index, col: 0} : {row: 0, col: index}).format?.italic);
    expect(values).toEqual([undefined, true, true, undefined]);
  } finally {runtime.dispose();}
});

it.each(["rowFormats", "columnFormats"] as const)("rejects noncanonical or unsupported %s without normalization", field => {
  const max = field === "rowFormats" ? 1048576 : 16384;
  const invalid = [
    [{start: 3, end: 6, format: {bold: true}}, {start: 6, end: 7, format: {italic: true}}],
    [{start: 6, end: 7, format: {bold: true}}, {start: 3, end: 4, format: {italic: true}}],
    [{start: 3, end: 4, format: {bold: true}}, {start: 5, end: 6, format: {bold: true}}],
    [{start: 3, end: max, format: {bold: true}}], [{start: 5, end: 4, format: {bold: true}}],
    [{start: -1, end: 4, format: {bold: true}}], [{start: 1.5, end: 4, format: {bold: true}}],
    [{start: 3, end: 4, format: {}}, ...(field === "rowFormats" ? [{start: 5, end: 6, format: {}}] : [])], [{start: 3, end: 4, format: {align: "centerAcrossSelection"}}],
    [{start: 3, end: 4, format: {dataBar: {}}}], [{start: 3, end: 4, format: {iconSet: {}}}],
  ];
  expect(invalid).toHaveLength(11);
  for (const runs of invalid) {
    const input = document(); Object.assign(input.sheets[sheetId], {[field]: runs});
    expect(loadWorkbookRuntime(input, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});

it.each(["rowFormats", "columnFormats"] as const)("rejects empty %s instead of accepting a second spelling of absence", field => {
  const input = document();
  expect(Object.hasOwn(input.sheets[sheetId], field)).toBe(false);
  input.sheets[sheetId][field] = [];
  expect(loadWorkbookRuntime(input, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
});

it("keeps a full-width run and 300 row runs sparse under a 5000-cell host limit", async () => {
  const input = document();
  input.sheets[sheetId].columnFormats = [{start: 0, end: 16383, format: {bgColor: "#ffffff"}}];
  input.sheets[sheetId].rowFormats = Array.from({length: 300}, (_, index) => ({start: index * 2, end: index * 2, format: {bold: true}}));
  const runtime = load(input, {maxCellReads: 5000, maxMaterializedCells: 5000});
  try {
    const entries = runtime.snapshot().formats(sheetId, {start: {row: 0, col: 0}, end: {row: 49, col: 19}});
    expect(entries).toHaveLength(1000);
    expect(entries[0].format).toEqual({bold: true, textColor: {hex: "#000000"}});
    expect(entries[20].format).toEqual({bgColor: {hex: "#ffffff"}, textColor: {hex: "#000000"}});
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 2, count: 1})).status).toBe("committed");
    const saved = runtime.snapshot().document();
    expect(saved.sheets[sheetId].rowFormats).toHaveLength(300);
    expect(saved.sheets[sheetId].columnFormats).toHaveLength(1);
    const reloaded = load(saved, {maxCellReads: 5000, maxMaterializedCells: 5000});
    try {expect(reloaded.snapshot().document()).toEqual(saved);} finally {reloaded.dispose();}
  } finally {runtime.dispose();}
});

it("lets note-only and hyperlink-only records fall through while an explicit format replaces the axes", () => {
  const input = document(), sheet = input.sheets[sheetId];
  sheet.columnFormats = [{start: 3, end: 16383, format: {bgColor: "#ffffff"}}];
  sheet.cells = [
    {row: 0, col: 3, data: {content: {kind: "literal", input: "", value: null}, note: {author: "Author", text: "note"}}},
    {row: 1, col: 3, data: {content: {kind: "literal", input: "", value: null}, hyperlink: {kind: "external", target: "https://example.com"}}},
    {row: 2, col: 3, data: {content: {kind: "literal", input: "", value: null}, format: {bold: true}}},
  ];
  const runtime = load(input);
  try {
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
    expect([0, 1, 2].map(row => runtime.snapshot().format(sheetId, {row, col: 3}).format?.bgColor))
      .toEqual([{hex: "#ffffff"}, {hex: "#ffffff"}, undefined]);
    expect(runtime.snapshot().format(sheetId, {row: 2, col: 3}).format?.bold).toBe(true);
  } finally {runtime.dispose();}
});

it("resolves theme-linked axis fills against the workbook palette", () => {
  const input = document();
  input.sheets[sheetId].columnFormats = [{start: 3, end: 16383, format: {bgColor: {kind: "theme", slot: "lt1"}}}];
  const runtime = load(input);
  try {
    expect(runtime.snapshot().format(sheetId, {row: 0, col: 3}).format?.bgColor).toEqual({hex: "#ffffff"});
    expect(runtime.snapshot().document().sheets[sheetId].columnFormats).toEqual([{start: 3, end: 16383, format: {bgColor: {kind: "theme", slot: "lt1"}}}]);
  } finally {runtime.dispose();}
});

it("keeps axis formats as authored sheet metadata outside partial range transfer and reference rewriting", () => {
  expect(["rowFormats", "columnFormats"].map(field => {
    const key = field as "rowFormats" | "columnFormats";
    return [SHEET_FIELD_OWNERSHIP[key], RANGE_TRANSFER_SHEET_FIELD_POLICY[key], REFERENCE_MOVE_SHEET_FIELD_POLICY[key]];
  })).toEqual([["authored", "exclude", "preserve"], ["authored", "exclude", "preserve"]]);
});
