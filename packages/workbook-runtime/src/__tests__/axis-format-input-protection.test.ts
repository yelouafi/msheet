import {formatCellDisplay} from "@msheet/formula/display-format";
import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument, type SingleWorkbookCommand} from "../index";
const sheetId = "sheet-1";
function fixture(): WorkbookDocument {
  const seed = createWorkbookRuntime({rows: 20, cols: 26}, () => {});
  const doc: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  doc.sheets[sheetId].columnFormats = [
    {start: 2, end: 2, format: {bgColor: "#00FF00"}}, {start: 3, end: 3, format: {bgColor: "#FFFFFF"}},
    {start: 7, end: 7, format: {displayFormat: "0%"}}, {start: 8, end: 8, format: {displayFormat: "@"}},
    {start: 10, end: 10, format: {displayFormat: '\"x\"@'}}, {start: 11, end: 11, format: {displayFormat: "General;@"}},
    {start: 12, end: 12, format: {locked: false}},
  ];
  doc.sheets[sheetId].rowFormats = [{start: 9, end: 9, format: {bgColor: "#0000FF"}}];
  return doc;
}
function load(doc = fixture()) {
  const result = loadWorkbookRuntime(doc, {resultAgreement: "recompute"}, error => {throw error;});
  if (result.status !== "loaded") throw Error(result.message); return result.runtime;
}
const band = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
it("parses from R1 without materializing equal bases and preserves fill on percent inference", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 10, col: 7, input: "0.5"}, {row: 9, col: 7, input: "0.5"}, {row: 0, col: 3, input: "50%"},
    ]})).status).toBe("committed");
    const snapshot = runtime.snapshot();
    expect(snapshot.cell(sheetId, {row: 10, col: 7})?.format).toBeUndefined();
    expect(formatCellDisplay({input: snapshot.cell(sheetId, {row: 10, col: 7})!.input, value: snapshot.cell(sheetId, {row: 10, col: 7})!.value, format: snapshot.authoredFormat(sheetId, {row: 10, col: 7})}, "en-US").text).toBe("50%");
    expect(formatCellDisplay({input: snapshot.cell(sheetId, {row: 9, col: 7})!.input, value: snapshot.cell(sheetId, {row: 9, col: 7})!.value, format: snapshot.authoredFormat(sheetId, {row: 9, col: 7})}, "en-US").text).toBe("0.5");
    expect(snapshot.format(sheetId, {row: 9, col: 7}).format?.bgColor).toEqual({hex: "#0000ff"});
    expect(snapshot.cell(sheetId, {row: 0, col: 3})?.format).toEqual({bgColor: "#ffffff", displayFormat: "0%"});
    expect(snapshot.document().sheets[sheetId].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it.each([false, true])("isolates parse cache by R1 base in either order (reverse=%s)", async reverse => {
  const doc = fixture();
  doc.sheets[sheetId].cells = [{row: 0, col: 1, data: {content: {kind: "literal", input: "", value: null}, format: {displayFormat: "@"}}}];
  const runtime = load(doc);
  try {
    const writes = [0, 8, 1].map(col => ({row: 0, col, input: "00123"}));
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: reverse ? writes.reverse() : writes})).status).toBe("committed");
    expect([0, 8, 1].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([{kind: "number", value: 123}, "00123", "00123"]);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 8})?.format).toBeUndefined();
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it("text axes suppress formulas and dependencies, swallow apostrophes and retain General parsing", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...["=A1+1", "TRUE", "1/2", "'abc"].map((input, row) => ({row, col: 8, input})),
      {row: 0, col: 10, input: "00123"}, {row: 0, col: 11, input: "00123"}, {row: 0, col: 0, input: "1"},
    ]})).status).toBe("committed");
    expect([0, 1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 8}))).toEqual([
      {input: "=A1+1", value: "=A1+1", source: {kind: "text"}}, {input: "TRUE", value: "TRUE", source: {kind: "text"}},
      {input: "1/2", value: "1/2", source: {kind: "text"}}, {input: "'abc", value: "abc", source: {kind: "text"}},
    ]);
    expect([10, 11].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual(["00123", "00123"]);
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "9"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 8})?.value).toBe("=A1+1");
    expect(runtime.snapshot().document().results.formulaEvaluations[sheetId] ?? []).toEqual([]);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(7);
  } finally {runtime.dispose();}
});
it.each(["fill", "autofill"] as const)("%s series parses with the transferred numeric base", async kind => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 6, input: "1"}, {row: 0, col: 7, input: "2"}]});
    const command: SingleWorkbookCommand = kind === "fill"
      ? {kind: "range.fill", sheetId, range: band(0, 7, 0, 8), options: {kind: "series", direction: "right", seriesType: "number", step: 1}}
      : {kind: "range.autofill", sheetId, source: band(0, 6, 0, 7), target: {row: 0, col: 8}};
    expect((await runtime.execute(command)).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 8})).toMatchObject({value: {kind: "number", value: 3}, source: {kind: "number"}});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 8})?.format).toEqual(kind === "fill" ? {displayFormat: "0%"} : {});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it("table conversion keeps the inherited percent format", async () => {
  const runtime = load();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 7, input: "0.5"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 7})?.format).toBeUndefined();
    await runtime.execute({kind: "table.create", sheetId, name: "Rates", start: {row: 0, col: 7}, end: {row: 2, col: 7}});
    expect((await runtime.execute({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"})).status).toBe("committed");
    expect(formatCellDisplay({input: runtime.snapshot().cell(sheetId, {row: 1, col: 7})!.input, value: runtime.snapshot().cell(sheetId, {row: 1, col: 7})!.value, format: runtime.snapshot().authoredFormat(sheetId, {row: 1, col: 7})}, "en-US").text).toBe("50%");
    expect(Object.keys(runtime.snapshot().document().tables)).toEqual([]);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
  } finally {runtime.dispose();}
});
it("protected writes and Clear Formats respect inherited protection and explicit-default masks", async () => {
  const doc = fixture();
  doc.sheets[sheetId].protection = {permissions: {...defaults, formatCells: true, sort: true}};
  doc.sheets[sheetId].cells = [{row: 4, col: 12, data: {content: {kind: "literal", input: "", value: null}, format: {}}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 12, input: "7"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 12})?.value).toEqual({kind: "number", value: 7});
    const before = runtime.snapshot();
    for (const command of [
      {kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "7"}]},
      {kind: "cells.write", sheetId, writes: [{row: 4, col: 12, input: "7"}]},
      {kind: "cells.clearFormatting", sheetId, ranges: [band(1, 12)]},
    ] as const) {
      expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"});
      expect(runtime.snapshot()).toBe(before);
    }
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
  } finally {runtime.dispose();}
});
it.each(["fill", "sort"] as const)("protected %s allows M1:M3 and rejects M1:N3", async kind => {
  const doc = fixture();
  doc.sheets[sheetId].protection = {permissions: {...defaults, formatCells: true, sort: true}};
  doc.sheets[sheetId].cells = [0, 1, 2].map((row) => ({row, col: 12, data: {content: {kind: "literal", input: String(3-row), value: {kind: "number", value: 3-row}}}}));
  const runtime = load(doc);
  try {
    const command = (endCol: number): SingleWorkbookCommand => kind === "fill"
      ? {kind: "range.fill", sheetId, range: band(0, 12, 2, endCol), options: {kind: "copy", direction: "down"}}
      : {kind: "range.sort", sheetId, range: band(0, 12, 2, endCol), hasHeaders: false, keys: [{kind: "value", col: 12, order: "asc"}]};
    const before = runtime.snapshot();
    expect(await runtime.execute(command(13))).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute(command(12))).status).toBe("committed");
    expect([0, 1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 12})?.value)).toEqual(kind === "fill"
      ? [{kind: "number", value: 3}, {kind: "number", value: 3}, {kind: "number", value: 3}]
      : [{kind: "number", value: 1}, {kind: "number", value: 2}, {kind: "number", value: 3}]);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it("nonBlankCells matches inherited bold but excludes explicit-default masks and row replacements", () => {
  const doc = fixture(); doc.sheets[sheetId].columnFormats = [{start: 1, end: 1, format: {bold: true}}];
  doc.sheets[sheetId].cells = [0, 1, 9].map(row => ({row, col: 1, data: {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}, ...(row === 1 ? {format: {}} : {})}}));
  const runtime = load(doc);
  try {
    const filter = {formatFields: ["bold"] as const};
    expect(runtime.snapshot().nonBlankCells(sheetId, [band(0, 0, 19, 25)], undefined, filter).map(({row, col}) => [row, col])).toEqual([[0, 1]]);
    expect(runtime.snapshot().nonBlankCells(sheetId, [band(0, 1, 9, 1)], undefined, filter).map(({row, col}) => [row, col])).toEqual([[0, 1]]);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it.each(["locked", "hiddenFormula"] as const)("Clear Formats rejects inherited %s even on an empty target", async field => {
  const doc = fixture();
  doc.sheets[sheetId].columnFormats = [{start: 12, end: 12, format: {[field]: false}}];
  doc.sheets[sheetId].protection = {permissions: {...defaults, formatCells: true}};
  const runtime = load(doc), before = runtime.snapshot();
  try {
    expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [band(1, 12)]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 12})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
  } finally {runtime.dispose();}
});
it("format paste preserves destination R1 protection while carrying source styling", async () => {
  const doc = fixture();
  doc.sheets[sheetId].cells = [
    {row: 0, col: 0, data: {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}, format: {bold: true}}},
    {row: 1, col: 0, data: {content: {kind: "literal", input: "8", value: {kind: "number", value: 8}}, format: {locked: false, italic: true}}},
  ];
  doc.sheets[sheetId].protection = {permissions: {...defaults, formatCells: true}};
  const runtime = load(doc);
  const paste = (row: number): SingleWorkbookCommand => ({kind: "range.pasteSpecial", sources: [runtime.snapshot().captureRange(sheetId, band(row, 0))],
    targetSheetId: sheetId, targetRange: band(1, 12), options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}});
  try {
    expect((await runtime.execute(paste(0))).status).toBe("committed");
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 1, col: 12})).toEqual({bold: true, locked: false});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 12})?.value).toBeNull();
    expect((await runtime.execute(paste(1))).status).toBe("committed");
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 1, col: 12})).toEqual({locked: false, italic: true});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it("content paste and full copy retain inherited unlocks", async () => {
  const doc = fixture();
  doc.sheets[sheetId].cells = [{row: 0, col: 0, data: {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}}}];
  doc.sheets[sheetId].protection = {permissions: {...defaults, formatCells: true}};
  const runtime = load(doc);
  try {
    const source = runtime.snapshot().captureRange(sheetId, band(0, 0));
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: band(1, 12),
      options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}})).status).toBe("committed");
    expect((await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: band(0, 0), targetStart: {row: 2, col: 12}})).status).toBe("committed");
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 2, col: 12})).toEqual({locked: false});
    expect((await runtime.execute({kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: band(1, 12), targetStart: {row: 2, col: 12}})).status).toBe("unchanged");
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 2, col: 12})).toEqual({locked: false});
    expect([1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 12})?.value)).toEqual([{kind: "number", value: 7}, {kind: "number", value: 7}]);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it("typed percent, date and formula-looking text retain R1 through undo, redo and strict reload", async () => {
  const runtime = load();
  try {
    const result = await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 10, col: 7, input: "0.5"}, {row: 0, col: 3, input: "50%"},
      {row: 0, col: 8, input: "=1+1"}, {row: 0, col: 2, input: "2026-01-02"},
    ]});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(result.status);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 8})).toEqual({input: "=1+1", value: "=1+1", source: {kind: "text"}});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})).toEqual({input: "1/2/2026", value: {kind: "number", value: 46024}, source: {kind: "temporal", temporalKind: "date"}, format: {bgColor: "#00ff00", displayFormat: "m/d/yy"}});
    expect(runtime.snapshot().format(sheetId, {row: 0, col: 2}).format?.bgColor).toEqual({hex: "#00ff00"});
    const saved = runtime.snapshot().document();
    expect(saved.sheets[sheetId].cells).toHaveLength(4);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 0, col: 3})).toEqual({bgColor: "#ffffff"});
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(saved);
    const reloaded = loadWorkbookRuntime(saved, {}, error => {throw error;});
    expect(reloaded.status).toBe("loaded"); if (reloaded.status !== "loaded") throw Error(reloaded.message);
    try {expect(reloaded.runtime.snapshot().document()).toEqual(saved);} finally {reloaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("Accounting axis input stays numeric", async () => {
  const doc = fixture();
  doc.sheets[sheetId].columnFormats = [{start: 4, end: 4, format: {displayFormat: '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-'}}];
  const runtime = load(doc);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "1234"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})).toMatchObject({value: {kind: "number", value: 1234}, source: {kind: "number"}});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});
it.each(["fill", "autofill"] as const)("%s parses the final transferred format over destination axes", async kind => {
  // S2c carries the source R1 format: plain sources mask target text axes with
  // explicit default, and an own source fill replaces the target text format.
  for (const scenario of ["targetText", "targetDefault", "sourceFill", "inheritedText"] as const) {
    const doc = fixture();
    delete doc.sheets[sheetId].rowFormats;
    if (scenario === "targetText") delete doc.sheets[sheetId].columnFormats;
    else doc.sheets[sheetId].columnFormats = [{start: 4, end: 4, format: {displayFormat: "@"}}];
    doc.sheets[sheetId].cells = [
      {row: 5, col: 2, data: {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}, ...(scenario === "sourceFill" ? {format: {bgColor: "#00ff00"}} : {})}},
      {row: 5, col: 3, data: {content: {kind: "literal", input: "2", value: {kind: "number", value: 2}}, ...(scenario === "sourceFill" ? {format: {bgColor: "#00ff00"}} : {})}},
      ...(scenario === "targetText" || scenario === "targetDefault" ? [{row: 5, col: 4, data: {content: {kind: "literal" as const, input: "", value: null}, format: scenario === "targetText" ? {displayFormat: "@"} : {}}}] : []),
    ];
    const runtime = load(doc);
    try {
      const command: SingleWorkbookCommand = kind === "fill"
        ? {kind: "range.fill", sheetId, range: band(5, 3, 5, 4), options: {kind: "series", direction: "right", seriesType: "number", step: 1}}
        : {kind: "range.autofill", sheetId, source: band(5, 2, 5, 3), target: {row: 5, col: 4}};
      expect((await runtime.execute(command)).status).toBe("committed");
      const snapshot = runtime.snapshot();
      expect(snapshot.cell(sheetId, {row: 5, col: 4})).toMatchObject({value: {kind: "number", value: 3}, source: {kind: "number"}});
      expect(snapshot.cell(sheetId, {row: 5, col: 4})?.format).toEqual(scenario === "sourceFill" ? {bgColor: "#00ff00"} : scenario === "targetText" ? undefined : {});
      expect(snapshot.authoredFormat(sheetId, {row: 5, col: 4})).toEqual(scenario === "sourceFill" ? {bgColor: "#00ff00"} : scenario === "targetText" ? undefined : {});
      expect(snapshot.document().sheets[sheetId].cells).toHaveLength(3);
    } finally {runtime.dispose();}
  }
});
it("range copy preserves inherited protection while carrying source styling", async () => {
  const doc = fixture();
  doc.sheets[sheetId].protection = {permissions: {...defaults, formatCells: true}};
  doc.sheets[sheetId].cells = [
    {row: 0, col: 0, data: {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}, format: {bold: true}}},
    {row: 1, col: 0, data: {content: {kind: "literal", input: "8", value: {kind: "number", value: 8}}, format: {locked: false, italic: true}}},
  ];
  const runtime = load(doc);
  const copy = (row: number): SingleWorkbookCommand => ({kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: band(row, 0), targetStart: {row: 1, col: 12}});
  try {
    expect((await runtime.execute(copy(0))).status).toBe("committed");
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 1, col: 12})).toEqual({bold: true, locked: false});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 12})?.value).toEqual({kind: "number", value: 7});
    expect((await runtime.execute(copy(1))).status).toBe("committed");
    expect(runtime.snapshot().authoredFormat(sheetId, {row: 1, col: 12})).toEqual({locked: false, italic: true});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 12})?.value).toEqual({kind: "number", value: 8});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it("text axis editor and find inputs preserve literal spelling", async () => {
  const runtime = load();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: ["=1+1", "00123", "TRUE"].map((input, row) => ({row, col: 8, input}))})).status).toBe("committed");
    expect([0, 1, 2].map(row => runtime.snapshot().cellEditorInput(sheetId, {row, col: 8}))).toEqual(["=1+1", "00123", "TRUE"]);
    expect(runtime.snapshot().findCells({sheetId, query: "=1+1", lookIn: "formulas", matchEntireCell: true}).map(({address, text}) => [address, text])).toEqual([["I1", "=1+1"]]);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
