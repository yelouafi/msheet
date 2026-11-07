import {readRangeCopySource} from "../range-copy-source";
import {preparePasteSpecialCells} from "../features/paste-special-cells";
import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as protectionDefaults} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument, type WorkbookCommand, type WorkbookDocument, type WorkbookRuntime} from "../index";
import {copyRangeCells} from "../features/copy-range-cells";
import {planBlankTransferFormats} from "../features/blank-transfer-formats";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {storedCells} from "../internal/cell-store";
import {generateSteps, runSequence} from "./helpers/differential-sequence";
const id = "sheet-1", yellow = {bgColor: "#ffff00"}, blue = {bgColor: "#0000ff"};
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
function fixture() {
  const seed = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  const document: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  document.sheets[id].columnFormats = [{start: 2, end: 2, format: yellow}];
  document.sheets[id].rowFormats = [{start: 9, end: 9, format: blue}];
  return document;
}
function load(document: unknown = fixture()) {
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.runtime;
}
function strict(runtime: WorkbookRuntime) {
  const document = runtime.snapshot().document(), reloaded = load(JSON.parse(JSON.stringify(document)));
  try {expect(reloaded.snapshot().document()).toEqual(document);} finally {reloaded.dispose();}
  for (const sheet of Object.values(document.sheets)) for (const {row, col, data} of sheet.cells) {
    if (data.format && Object.keys(data.format).length === 0)
      expect(!!sheet.rowFormats?.some(run => row >= run.start && row <= run.end) || !!sheet.columnFormats?.some(run => col >= run.start && col <= run.end)).toBe(true);
  }
}
async function step(runtime: WorkbookRuntime, command: WorkbookCommand, status: "committed" | "unchanged" = "committed") {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result.status).toBe(status); strict(runtime);
  if (result.status === "committed") {
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before); strict(runtime);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after); strict(runtime);
  }
}
const transfer = (kind: "range.copy" | "range.move", row: number, col: number, toRow: number, toCol: number, endRow = row) =>
  ({kind, sourceSheetId: id, sourceRange: range(row, col, endRow), targetSheetId: id, targetStart: {row: toRow, col: toCol}} as const);
it("copies blank R1 formats and keeps equal bases sparse", async () => {
  const runtime = load();
  try {
    await step(runtime, transfer("range.copy", 2, 2, 2, 0));
    expect(runtime.snapshot().cell(id, {row: 2, col: 0})?.format).toEqual(yellow);
    await step(runtime, transfer("range.copy", 3, 0, 3, 2));
    expect(runtime.snapshot().cell(id, {row: 3, col: 2})?.format).toEqual({});
    await step(runtime, transfer("range.copy", 1, 2, 6, 2, 3));
    expect(runtime.snapshot().cell(id, {row: 7, col: 2})).toBeUndefined();
    expect(runtime.snapshot().cell(id, {row: 8, col: 2})?.format).toEqual({});
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it("range documents retain clipped local runs in a second workbook", async () => {
  const source = load(), target = load();
  try {
    const captured = exportWorkbookRangeDocument(source.snapshot().captureRange(id, range(1, 2, 3)));
    await step(target, {kind: "range.paste", source: importWorkbookRangeDocument(JSON.parse(JSON.stringify(captured))), targetSheetId: id, targetStart: {row: 2, col: 0}});
    expect(target.snapshot().cell(id, {row: 2, col: 0})?.format).toEqual(yellow);
    expect(captured.axisFormats).toEqual({columnFormats: [{start: 0, end: 0, format: yellow}]});
    expect(target.snapshot().document().sheets[id].cells).toHaveLength(3);
    const plain = exportWorkbookRangeDocument(source.snapshot().captureRange(id, range(3, 0)));
    await step(target, {kind: "range.paste", source: importWorkbookRangeDocument(plain), targetSheetId: id, targetStart: {row: 3, col: 2}});
    expect(target.snapshot().cell(id, {row: 3, col: 2})?.format).toEqual({});
    await step(target, {kind: "range.paste", source: importWorkbookRangeDocument(captured), targetSheetId: id, targetStart: {row: 6, col: 2}}, "unchanged");
    expect(target.snapshot().cell(id, {row: 7, col: 2})).toBeUndefined();
    expect(target.snapshot().document().sheets[id].cells).toHaveLength(4);
    const rowCapture = exportWorkbookRangeDocument(source.snapshot().captureRange(id, range(8, 1, 10, 3)));
    expect(rowCapture.axisFormats).toEqual({rowFormats: [{start: 1, end: 1, format: blue}], columnFormats: [{start: 1, end: 1, format: yellow}]});
    const other = load();
    try {
      await step(other, {kind: "range.paste", source: importWorkbookRangeDocument(rowCapture), targetSheetId: id, targetStart: {row: 14, col: 4}});
      expect(other.snapshot().cell(id, {row: 15, col: 4})?.format).toEqual(blue);
      expect(other.snapshot().cell(id, {row: 14, col: 5})?.format).toEqual(yellow);
      expect(other.snapshot().cell(id, {row: 14, col: 4})).toBeUndefined();
      expect(other.snapshot().document().sheets[id].cells).toHaveLength(5);
    } finally {other.dispose();}
  } finally {source.dispose(); target.dispose();}
});
it("cut carries R1 and vacated sources fall back to axes", async () => {
  const runtime = load();
  try {
    await step(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 4, col: 2, input: "5"}, {row: 5, col: 0, input: "6"}]});
    await step(runtime, transfer("range.move", 4, 2, 4, 0));
    expect(runtime.snapshot().cell(id, {row: 4, col: 0})).toMatchObject({format: yellow, value: {kind: "number", value: 5}});
    expect(runtime.snapshot().cell(id, {row: 4, col: 2})).toBeUndefined();
    expect(runtime.snapshot().authoredFormat(id, {row: 4, col: 2})).toEqual(yellow);
    await step(runtime, transfer("range.move", 5, 0, 5, 2));
    expect(runtime.snapshot().cell(id, {row: 5, col: 2})).toMatchObject({format: {}, value: {kind: "number", value: 6}});
    expect(runtime.snapshot().cell(id, {row: 5, col: 0})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(2);
    await step(runtime, transfer("range.move", 12, 2, 12, 0));
    expect(runtime.snapshot().cell(id, {row: 12, col: 0})?.format).toEqual(yellow);
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(3);
  } finally {runtime.dispose();}
});
it("fill down overwrites row bases while equal blank lanes stay sparse", async () => {
  const runtime = load();
  try {
    await step(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 8, col: 0, input: "1"}]});
    await step(runtime, {kind: "range.fill", sheetId: id, range: range(8, 0, 10), options: {kind: "copy", direction: "down"}});
    expect(runtime.snapshot().cell(id, {row: 9, col: 0})?.format).toEqual({});
    expect(runtime.snapshot().cell(id, {row: 10, col: 0})?.format).toBeUndefined();
    await step(runtime, {kind: "range.fill", sheetId: id, range: range(8, 2, 10), options: {kind: "copy", direction: "down"}});
    expect(runtime.snapshot().cell(id, {row: 9, col: 2})?.format).toEqual(yellow);
    expect(runtime.snapshot().cell(id, {row: 10, col: 2})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(4);
  } finally {runtime.dispose();}
});
it.each(["fill-right", "autofill-copy"])("%s carries blank effective formats", async kind => {
  const runtime = load();
  try {
    await step(runtime, kind === "fill-right" ? {kind: "range.fill", sheetId: id, range: range(4, 2, 4, 4), options: {kind: "copy", direction: "right"}}
      : {kind: "range.autofill", sheetId: id, source: range(4, 2), target: {row: 4, col: 4}});
    expect(runtime.snapshot().cell(id, {row: 4, col: 3})?.format).toEqual(yellow);
    expect(runtime.snapshot().cell(id, {row: 4, col: 4})?.format).toEqual(yellow);
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(2);
  } finally {runtime.dispose();}
});
it.each(["fill-series", "autofill-series"])("%s parses using the final transferred format", async kind => {
  const document = fixture(); document.sheets[id].rowFormats = [{start: 9, end: 9, format: {displayFormat: "@"}}];
  const runtime = load(document);
  try {
    await step(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 7, col: 0, input: "1"}, {row: 8, col: 0, input: "2"}]});
    await step(runtime, kind === "fill-series" ? {kind: "range.fill", sheetId: id, range: range(8, 0, 10), options: {kind: "series", direction: "down", seriesType: "number", step: 1}}
      : {kind: "range.autofill", sheetId: id, source: range(7, 0, 8), target: {row: 10, col: 0}});
    expect(runtime.snapshot().cell(id, {row: 9, col: 0})).toMatchObject({value: {kind: "number", value: 3}, format: {}});
    expect(runtime.snapshot().cell(id, {row: 10, col: 0})?.value).toEqual({kind: "number", value: 4});
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(4);
  } finally {runtime.dispose();}
});
it("paste-special formats (format painter path) carries blank R1 formats", async () => {
  const runtime = load(), options = {mode: "formats", operation: "none", skipBlanks: false, transpose: false} as const;
  try {
    await step(runtime, {kind: "range.pasteSpecial", sources: [runtime.snapshot().captureRange(id, range(3, 6))], targetSheetId: id, targetRange: range(3, 2), options});
    expect(runtime.snapshot().cell(id, {row: 3, col: 2})?.format).toEqual({});
    await step(runtime, {kind: "range.pasteSpecial", sources: [runtime.snapshot().captureRange(id, range(5, 2))], targetSheetId: id, targetRange: range(5, 6), options});
    expect(runtime.snapshot().cell(id, {row: 5, col: 6})?.format).toEqual(yellow);
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(2);
  } finally {runtime.dispose();}
});
it("sort carries value records' R1 formats and leaves blank axis styles on rows", async () => {
  const document = fixture(); document.sheets[id].rowFormats = [{start: 0, end: 0, format: blue}];
  const runtime = load(document);
  try {
    await step(runtime, {kind: "cells.write", sheetId: id, writes: [5, 4, 3, 2, 1].map((value, row) => ({row, col: 0, input: String(value)}))});
    expect(runtime.snapshot().cell(id, {row: 0, col: 0})?.format).toBeUndefined();
    await step(runtime, {kind: "range.sort", sheetId: id, range: range(0, 0, 4, 1), hasHeaders: false, keys: [{kind: "value", col: 0, order: "asc"}]});
    expect(runtime.snapshot().cell(id, {row: 4, col: 0})).toMatchObject({value: {kind: "number", value: 5}, format: blue});
    expect(runtime.snapshot().authoredFormat(id, {row: 0, col: 0})).toEqual({});
    expect(runtime.snapshot().authoredFormat(id, {row: 0, col: 1})).toEqual(blue);
    expect(runtime.snapshot().authoredFormat(id, {row: 4, col: 1})).toBeUndefined();
    expect(runtime.snapshot().cell(id, {row: 0, col: 1})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(5);
  } finally {runtime.dispose();}
});
it("equal 5000-row bands skip enumeration; differing 10000-row bands reject before materializing", () => {
  const columns = [{start: 0, end: 1, format: yellow}];
  const equal = copyRangeCells({cells: null, name: "Sheet1", rows: 10000, cols: 3, columnFormats: columns}, {cells: null, rows: 10000, cols: 3, columnFormats: columns},
    {topLeft: {row: 0, col: 0}, bottomRight: {row: 4999, col: 0}}, {row: 0, col: 1}, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 5000, maxCellReads: 20})));
  expect([...storedCells(equal.cells)]).toEqual([]); expect(equal.changes).toHaveLength(0);
  expect(() => copyRangeCells({cells: null, name: "Sheet1", rows: 10000, cols: 3, columnFormats: columns}, {cells: null, rows: 10000, cols: 3},
    {topLeft: {row: 0, col: 0}, bottomRight: {row: 9999, col: 0}}, {row: 0, col: 2}, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 5000, maxCellReads: 20}))))
    .toThrow("Calculation limit exceeded: maxMaterializedCells");
});
it("transfer harness strictly reloads each command and exact undo/redo with axis coverage", async () => {
  const steps: WorkbookCommand[] = [transfer("range.copy", 2, 2, 2, 0), transfer("range.copy", 3, 0, 3, 2), transfer("range.move", 2, 0, 4, 0),
    {kind: "range.fill", sheetId: id, range: range(8, 2, 10), options: {kind: "copy", direction: "down"}},
    {kind: "range.autofill", sheetId: id, source: range(12, 2), target: {row: 12, col: 4}}];
  expect(steps).toHaveLength(5);
  expect(await runSequence(steps, {rows: 30, cols: 10, sheets: 1, length: 5, authoredAxes: true})).toBeNull();
});
it.each([
  {columnFormats: [{start: 1, end: 1, format: yellow}]},
  {rowFormats: [{start: 0, end: 3, format: blue}]},
  {rowFormats: []},
  {columnFormats: [{start: 0, end: 0, format: {}}]},
  {columnFormats: [{start: 0, end: 0, format: yellow}, {start: 0, end: 0, format: blue}]},
])("range documents reject invalid local axis context %#", axisFormats => {
  const runtime = load();
  try {
    const document = exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range(1, 2, 3)));
    expect(() => importWorkbookRangeDocument({...document, axisFormats})).toThrow();
  } finally {runtime.dispose();}
});
it("large differing blank copy rejects without publication or history changes", async () => {
  const document = fixture(); document.sheets[id].gridRows = 10000;
  const loaded = loadWorkbookRuntime(document, {calculationLimits: {maxMaterializedCells: 5000}}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute(transfer("range.copy", 0, 2, 0, 0, 9999))).toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(0); strict(runtime);
  } finally {runtime.dispose();}
});
it.each(["range.copy", "range.move"] as const)("%s settles explicit default when leaving axis coverage", async kind => {
  const runtime = load();
  try {
    await step(runtime, {kind: "cells.clearFormatting", sheetId: id, ranges: [range(2, 2)]});
    await step(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 2, col: 2, input: "7"}]});
    await step(runtime, transfer(kind, 2, 2, 2, 0));
    expect(runtime.snapshot().cell(id, {row: 2, col: 0})?.format).toBeUndefined();
    expect(runtime.snapshot().cell(id, {row: 2, col: 0})?.value).toEqual({kind: "number", value: 7});
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(kind === "range.copy" ? 2 : 1);
  } finally {runtime.dispose();}
});
it("copy overlap reads original blank bases and preserves owned source formats", async () => {
  const runtime = load();
  try {
    await step(runtime, {kind: "cells.format", sheetId: id, writes: [{row: 2, col: 2, format: {bgColor: "#ff0000"}}]});
    await step(runtime, {kind: "range.copy", sourceSheetId: id, sourceRange: range(1, 2, 3), targetSheetId: id, targetStart: {row: 2, col: 2}});
    expect(runtime.snapshot().cell(id, {row: 2, col: 2})).toBeUndefined();
    expect(runtime.snapshot().cell(id, {row: 3, col: 2})?.format).toEqual({bgColor: "#ff0000"});
    expect(runtime.snapshot().cell(id, {row: 4, col: 2})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});
it.each(["up", "left"] as const)("autofill %s aligns repeating blank axis formats at a partial tile", async direction => {
  const document = fixture(); document.sheets[id].rowFormats = [{start: 6, end: 6, format: blue}];
  const runtime = load(document);
  try {
    const vertical = direction === "up";
    await step(runtime, {kind: "range.autofill", sheetId: id, source: vertical ? range(5, 0, 6) : range(5, 1, 5, 2), target: vertical ? {row: 0, col: 0} : {row: 5, col: 0}});
    if (vertical) {
      expect(runtime.snapshot().cell(id, {row: 0, col: 0})?.format).toEqual(blue);
      expect(runtime.snapshot().cell(id, {row: 1, col: 0})).toBeUndefined();
      expect(runtime.snapshot().cell(id, {row: 4, col: 0})?.format).toEqual(blue);
      expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(3);
    } else {
      expect(runtime.snapshot().cell(id, {row: 5, col: 0})?.format).toEqual(yellow);
      expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
    }
  } finally {runtime.dispose();}
});

it.each([11, 42])("axis transfer seed %i keeps strict reload, coverage and exact history", async seed => {
  const config = {rows: 30, cols: 10, sheets: 1, length: 40, authoredAxes: true};
  const steps = generateSteps(seed, config, ["copy", "move", "fill", "autofill", "sort", "write"]);
  expect(steps).toHaveLength(40);
  const rejections: string[] = [];
  expect(await runSequence(steps, config, rejections)).toBeNull();
  expect(rejections.filter(entry => !["unchanged", "invalidRangeMove"].includes(entry.split(":")[1]))).toEqual([]);
});

it("format paste skips equal blank bands before per-cell reads", () => {
  const document = fixture(); document.sheets[id].gridRows = 10000;
  const runtime = load(document);
  try {
    const source = readRangeCopySource(runtime.snapshot().captureRange(id, range(0, 2, 4999)));
    const result = preparePasteSpecialCells({sources: [source], destination: null, destinationAxes: {columnFormats: [{start: 4, end: 4, format: yellow}], rowFormats: [{start: 9, end: 9, format: blue}]},
      defaultTextColor: document.defaultTextColor, target: range(0, 4, 4999), options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}, readDestinationValue: () => null},
      createCalculationBudget(resolveCalculationLimits({maxCellReads: 20, maxMaterializedCells: 5000})));
    expect(result.changes).toHaveLength(0); expect(result.affected).toHaveLength(0); expect(result.cells).toBeNull();
    expect(result.hasFormatTargets).toBe(true);
  } finally {runtime.dispose();}
});
it("transposed blank format paste keeps source row precedence over its column", async () => {
  const runtime = load();
  try {
    const source = runtime.snapshot().captureRange(id, range(8, 1, 10, 3));
    await step(runtime, {kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(14, 4, 16, 6),
      options: {mode: "formats", operation: "none", transpose: true, skipBlanks: false}});
    expect(runtime.snapshot().cell(id, {row: 14, col: 5})?.format).toEqual(blue);
    expect(runtime.snapshot().cell(id, {row: 15, col: 5})?.format).toEqual(blue);
    expect(runtime.snapshot().cell(id, {row: 15, col: 4})?.format).toEqual(yellow);
    expect(runtime.snapshot().cell(id, {row: 14, col: 4})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(5);
  } finally {runtime.dispose();}
});
it.each([false, true])("same-coordinate blank cross-workbook paste transfers axis context (styled destination %s)", styledDestination => {
  const sourceDocument = fixture(), destinationDocument = fixture();
  if (styledDestination) delete sourceDocument.sheets[id].columnFormats; else delete destinationDocument.sheets[id].columnFormats;
  const source = load(sourceDocument), destination = load(destinationDocument);
  return (async () => {
    try {
      const captured = exportWorkbookRangeDocument(source.snapshot().captureRange(id, range(2, 2)));
      await step(destination, {kind: "range.paste", source: importWorkbookRangeDocument(captured), targetSheetId: id, targetStart: {row: 2, col: 2}});
      expect(destination.snapshot().cell(id, {row: 2, col: 2})?.format).toEqual(styledDestination ? {} : yellow);
      expect(destination.snapshot().document().sheets[id].cells).toHaveLength(1);
    } finally {source.dispose(); destination.dispose();}
  })();
});
it.each([false, true])("same-coordinate blank cross-sheet copy transfers axis context (styled destination %s)", async styledDestination => {
  const runtime = load();
  try {
    await step(runtime, {kind: "sheet.create", name: "Plain"});
    await step(runtime, {kind: "range.copy", sourceSheetId: styledDestination ? "sheet-2" : id, targetSheetId: styledDestination ? id : "sheet-2",
      sourceRange: range(2, 2), targetStart: {row: 2, col: 2}});
    const sheetId = styledDestination ? id : "sheet-2";
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})?.format).toEqual(styledDestination ? {} : yellow);
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});

function bandedFixture() {
  const document = fixture(), sheet = document.sheets[id];
  sheet.gridRows = 3000; sheet.gridCols = 30;
  sheet.columnFormats = undefined;
  sheet.rowFormats = Array.from({length: 2000}, (_, row) => ({start: row, end: row, format: row % 2 ? blue : yellow}));
  sheet.cells = Array.from({length: 20000}, (_, index) => ({row: Math.floor(index / 10), col: index % 10,
    data: {content: {kind: "literal", input: String(index), value: {kind: "number", value: index}}}}));
  return document;
}
it.each(["range.copy", "range.move", "range.paste"] as const)("banded %s commits with 20000 stored donors and 4000 format-only records", async kind => {
  const document = bandedFixture();
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "recompute"}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    const command = kind === "range.paste" ? {kind, source: runtime.snapshot().captureRange(id, range(0, 0, 1999, 11)), targetSheetId: id, targetStart: {row: 1, col: 15}}
      : {kind, sourceSheetId: id, sourceRange: range(0, 0, 1999, 11), targetSheetId: id, targetStart: {row: 1, col: 15}};
    expect(await runtime.execute(command))
      .toMatchObject({status: "committed"});
    const cells = runtime.snapshot().document().sheets[id].cells;
    expect(cells).toHaveLength(kind === "range.move" ? 24000 : 44000);
    expect(cells.filter(cell => cell.data.content.kind === "literal" && cell.data.content.value === null)).toHaveLength(4000);
    expect(runtime.snapshot().cell(id, {row: 1, col: 25})).toMatchObject({value: null, format: yellow});
    expect(runtime.snapshot().cell(id, {row: 2, col: 26})).toMatchObject({value: null, format: blue});
    expect(runtime.snapshot().cell(id, {row: 2000, col: 26})).toMatchObject({value: null, format: blue});
    expect(runtime.snapshot().cell(id, {row: 2000, col: 24})).toMatchObject({value: {kind: "number", value: 19999}, format: blue});
  } finally {runtime.dispose();}
}, 30000);

it("banded blank donors are bucketed under 200000 reads", () => {
  const document = bandedFixture(), sheet = document.sheets[id];
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "recompute"}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    const source = readRangeCopySource(runtime.snapshot().captureRange(id, range(0, 0, 1999, 11)));
    const blanks = [...planBlankTransferFormats({...source.sheet, rowFormats: sheet.rowFormats}, {cells: null, rowFormats: sheet.rowFormats},
      {topLeft: {row: 0, col: 0}, bottomRight: {row: 1999, col: 11}}, {topLeft: {row: 1, col: 15}, bottomRight: {row: 2000, col: 26}},
      createCalculationBudget(resolveCalculationLimits({maxCellReads: 200000})))];
    expect(blanks).toHaveLength(4000);
    expect(blanks[0]).toEqual({row: 1, col: 25, format: yellow});
    expect(blanks[3999]).toEqual({row: 2000, col: 26, format: blue});
  } finally {runtime.dispose();}
});

it.each([false, true])("public format paste leaves equal blank bands unchanged under bounded reads (outside borders %s)", async outsideBorders => {
  const document = fixture(); document.sheets[id].gridRows = 5000;
  document.sheets[id].columnFormats = [{start: 2, end: 2, format: yellow}, {start: 4, end: 4, format: yellow}];
  if (outsideBorders) document.sheets[id].borderEdges = {"v:9:2": {start: {order: 0, style: {color: "#ff0000", width: 1, lineStyle: "solid"}}}};
  const loaded = loadWorkbookRuntime(document, {calculationLimits: {maxMaterializedCells: 5000, maxCellReads: 1000}}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    const source = runtime.snapshot().captureRange(id, range(0, 2, 4999)), before = runtime.snapshot();
    expect(await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(0, 4, 4999),
      options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}})).toMatchObject({status: "unchanged"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(0);
    expect(Object.keys(runtime.snapshot().document().sheets[id].borderEdges)).toHaveLength(outsideBorders ? 1 : 0);
  } finally {runtime.dispose();}
});

it("capture clamps wide row and column runs to B3:D5 before a cross-workbook paste", async () => {
  const document = fixture();
  document.sheets[id].rowFormats = [{start: 0, end: 19, format: blue}];
  document.sheets[id].columnFormats = [{start: 0, end: 9, format: yellow}];
  const source = load(document), target = load();
  try {
    const captured = exportWorkbookRangeDocument(source.snapshot().captureRange(id, range(2, 1, 4, 3)));
    expect(captured.axisFormats).toEqual({rowFormats: [{start: 0, end: 2, format: blue}], columnFormats: [{start: 0, end: 2, format: yellow}]});
    await step(target, {kind: "range.paste", source: importWorkbookRangeDocument(JSON.parse(JSON.stringify(captured))), targetSheetId: id, targetStart: {row: 14, col: 4}});
    expect(target.snapshot().document().sheets[id].cells).toHaveLength(9);
    expect(target.snapshot().cell(id, {row: 14, col: 4})?.format).toEqual(blue);
    expect(target.snapshot().cell(id, {row: 16, col: 6})?.format).toEqual(blue);
    expect(target.snapshot().cell(id, {row: 17, col: 6})).toBeUndefined();
  } finally {source.dispose(); target.dispose();}
});

it.each(["fill-series", "autofill-series"])("%s transfers blank-lane axis formats alongside numeric series", async kind => {
  const runtime = load();
  try {
    await step(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 7, col: 1, input: "1"}, {row: 8, col: 1, input: "2"}]});
    await step(runtime, kind === "fill-series" ? {kind: "range.fill", sheetId: id, range: range(8, 1, 10, 2), options: {kind: "series", direction: "down", seriesType: "number", step: 1}}
      : {kind: "range.autofill", sheetId: id, source: range(7, 1, 8, 2), target: {row: 10, col: 2}});
    expect(runtime.snapshot().cell(id, {row: 9, col: 1})).toMatchObject({value: {kind: "number", value: 3}, format: {}});
    expect(runtime.snapshot().cell(id, {row: 10, col: 1})?.value).toEqual({kind: "number", value: 4});
    expect(runtime.snapshot().cell(id, {row: 9, col: 2})).toMatchObject({value: null, format: yellow});
    expect(runtime.snapshot().cell(id, {row: 10, col: 2})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(5);
  } finally {runtime.dispose();}
});

it("no-op format paste on a protected sheet still requires formatCells permission", async () => {
  const runtime = load();
  try {
    const source = runtime.snapshot().captureRange(id, range(1, 2, 3));
    await step(runtime, {kind: "sheet.protect", sheetId: id, definition: {permissions: {...protectionDefaults, formatCells: false}}});
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(5, 2, 7),
      options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(0);
    expect(await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(5, 6, 7),
      options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("fill series transfers a blank lane without a numeric seed and preserves destination content", async () => {
  const runtime = load();
  try {
    await step(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 9, col: 2, input: "keep"}]});
    await step(runtime, {kind: "range.fill", sheetId: id, range: range(8, 2, 10), options: {kind: "series", direction: "down", seriesType: "number", step: 1}});
    expect(runtime.snapshot().cell(id, {row: 9, col: 2})).toMatchObject({value: "keep", format: yellow});
    expect(runtime.snapshot().cell(id, {row: 10, col: 2})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});
