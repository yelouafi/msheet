import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from "../index";
import {readAxisFormatRuns} from "../read-axis-format-runs";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {CellEditor} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
import {presentCellFormat} from "@msheet/core/cell-format";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
const sheetId = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
function document(): WorkbookDocument {
  const seed = createWorkbookRuntime({rows: 10000, cols: 26}, () => {});
  const doc = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose(); return doc;
}
function load(doc: WorkbookDocument) {
  const result = loadWorkbookRuntime(doc, {resultAgreement: "recompute"}, error => {throw error;});
  if (result.status !== "loaded") throw Error(result.message); return result.runtime;
}
const fill = (hex: string) => ({bgColor: {hex}, textColor: {hex: "#000000"}});
it("splits axis runs at explicit empty and bold formats but includes value-only records", () => {
  const doc = document(), sheet = doc.sheets[sheetId];
  sheet.columnFormats = [{start: 2, end: 2, format: {bgColor: "#ffff00"}}];
  sheet.cells = [
    {row: 1, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
    {row: 2, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {bold: true}}},
    {row: 3, col: 2, data: {content: {kind: "literal", input: "x", value: "x"}}},
  ];
  const runtime = load(doc), before = runtime.snapshot();
  try {
    expect(before.axisFormatRuns(sheetId, [range(0, 2, 4, 2)], 10)).toEqual({runs: [
      {row: 0, startCol: 2, endCol: 2, format: fill("#ffff00")},
      {row: 3, startCol: 2, endCol: 2, format: fill("#ffff00")},
      {row: 4, startCol: 2, endCol: 2, format: fill("#ffff00")},
    ], exceeded: false});
    expect(before.document().sheets[sheetId].cells).toHaveLength(3);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("replaces the entire column base with the row base", () => {
  const doc = document();
  doc.sheets[sheetId].columnFormats = [{start: 2, end: 2, format: {bgColor: "#ff0000"}}];
  doc.sheets[sheetId].rowFormats = [{start: 1, end: 1, format: {bgColor: "#0000ff"}}];
  const runtime = load(doc);
  try {expect(runtime.snapshot().axisFormatRuns(sheetId, [range(0, 1, 2, 3)], 10)).toEqual({runs: [
    {row: 0, startCol: 2, endCol: 2, format: fill("#ff0000")},
    {row: 1, startCol: 1, endCol: 3, format: fill("#0000ff")},
    {row: 2, startCol: 2, endCol: 2, format: fill("#ff0000")},
  ], exceeded: false});} finally {runtime.dispose();}
});
it("clips both inclusive column endpoints to the requested range", () => {
  const doc = document(); doc.sheets[sheetId].columnFormats = [{start: 2, end: 4, format: {bgColor: "#ffff00"}}];
  const runtime = load(doc);
  try {expect(runtime.snapshot().axisFormatRuns(sheetId, [range(0, 3, 0, 5)], 10)).toEqual({runs: [
    {row: 0, startCol: 3, endCol: 4, format: fill("#ffff00")},
  ], exceeded: false});} finally {runtime.dispose();}
});
it("resolves theme axis fills through the cell format color boundary", () => {
  const doc = document(); doc.sheets[sheetId].columnFormats = [{start: 0, end: 0, format: {bgColor: {kind: "theme", slot: "lt1"}}}];
  const runtime = load(doc);
  try {expect(runtime.snapshot().axisFormatRuns(sheetId, [range(0, 0)], 1)).toEqual({runs: [
    {row: 0, startCol: 0, endCol: 0, format: fill("#ffffff")},
  ], exceeded: false});} finally {runtime.dispose();}
});
it("differentially matches authoredFormat across a six by six union with row precedence and record masks", () => {
  const doc = document(), sheet = doc.sheets[sheetId];
  delete doc.defaultTextColor;
  sheet.columnFormats = [
    {start: 0, end: 1, format: {bgColor: "#ffff00"}},
    {start: 2, end: 3, format: {bgColor: "#ff0000"}},
    {start: 4, end: 5, format: {bold: true}},
  ];
  sheet.rowFormats = [{start: 1, end: 2, format: {bgColor: "#0000ff"}},
    {start: 3, end: 3, format: {italic: true}}, {start: 4, end: 4, format: {bold: true}}];
  sheet.cells = [
    {row: 0, col: 1, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
    {row: 0, col: 3, data: {content: {kind: "literal", input: "x", value: "x"}}},
    {row: 1, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {bold: true}}},
    {row: 2, col: 4, data: {content: {kind: "literal", input: "", value: null}, format: {}}},
    {row: 3, col: 0, data: {content: {kind: "literal", input: "y", value: "y"}}},
    {row: 4, col: 3, data: {content: {kind: "literal", input: "", value: null}, format: {bold: true}}},
    {row: 5, col: 5, data: {content: {kind: "literal", input: "z", value: "z"}}},
  ];
  const runtime = load(doc), snapshot = runtime.snapshot();
  try {
    const result = snapshot.axisFormatRuns(sheetId, [range(0, 0, 3, 5), range(2, 0, 5, 3), range(4, 2, 5, 5)], 100);
    expect(result.exceeded).toBe(false); expect(result.runs).toHaveLength(13);
    expect(snapshot.document().sheets[sheetId].cells).toHaveLength(7);
    let inherited = 0, masked = 0;
    for (let row = 0; row < 6; row++) for (let col = 0; col < 6; col++) {
      const coverage = result.runs.filter(run => run.row === row && run.startCol <= col && run.endCol >= col);
      const record = sheet.cells.find(cell => cell.row === row && cell.col === col);
      if (record?.data.format !== undefined) {
        expect(coverage).toHaveLength(0); masked++;
      } else {
        expect(coverage).toHaveLength(1); inherited++;
        expect(presentCellFormat(coverage[0].format)).toEqual(snapshot.authoredFormat(sheetId, {row, col}));
      }
    }
    expect([inherited, masked]).toEqual([32, 4]);
    expect(snapshot.authoredFormat(sheetId, {row: 1, col: 0})).toEqual({bgColor: "#0000ff"});
    expect(snapshot.authoredFormat(sheetId, {row: 3, col: 4})).toEqual({italic: true});
    expect(runtime.snapshot()).toBe(snapshot);
  } finally {runtime.dispose();}
});
it("exceeds two runs before visiting 900 distant value-only records under a small calculation budget", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 100; row < 1000; row++) editor.set(row, 0, {content: {kind: "literal", input: "x", value: "x"}});
  const {cells, changes} = editor.finish(); expect(changes).toHaveLength(900);
  const budget = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxExpressionSteps: 100});
  expect(readAxisFormatRuns({cells, columnFormats: [{start: 0, end: 0, format: {bgColor: "#ffff00"}}]},
    [range(0, 0, 999, 0)], 2, budget)).toEqual({runs: [
      {row: 0, startCol: 0, endCol: 0, format: {bgColor: {hex: "#ffff00"}}},
      {row: 1, startCol: 0, endCol: 0, format: {bgColor: {hex: "#ffff00"}}},
    ], exceeded: true});
});
it("resolves custom palette axis runs and preserves retained snapshot colours after palette publication", async () => {
  const doc = document(); doc.colorTheme = {colors: {...OFFICE_COLOR_THEME.colors, lt1: "#123456"}};
  doc.sheets[sheetId].columnFormats = [{start: 0, end: 0, format: {bgColor: {kind: "theme", slot: "lt1"}}}];
  const runtime = load(doc), before = runtime.snapshot();
  try {
    const retained = before.axisFormatRuns(sheetId, [range(0, 0)], 1);
    expect(retained).toEqual({runs: [{row: 0, startCol: 0, endCol: 0, format: fill("#123456")}], exceeded: false});
    expect((await runtime.execute({kind: "workbook.setColorTheme", expectedColorTheme: before.colorTheme,
      colorTheme: {colors: {...before.colorTheme.colors, lt1: "#654321"}}})).status).toBe("committed");
    expect(runtime.snapshot().axisFormatRuns(sheetId, [range(0, 0)], 1)).toEqual({runs: [
      {row: 0, startCol: 0, endCol: 0, format: fill("#654321")},
    ], exceeded: false});
    expect(before.axisFormatRuns(sheetId, [range(0, 0)], 1)).toEqual(retained);
    expect(retained.runs[0].format.bgColor).toEqual({hex: "#123456"});
  } finally {runtime.dispose();}
});
it("stops once a third run exceeds maxRuns two", () => {
  const doc = document(); doc.sheets[sheetId].columnFormats = [{start: 0, end: 2, format: {bgColor: "#ffff00"}}];
  const runtime = load(doc);
  try {
    expect(runtime.snapshot().axisFormatRuns(sheetId, [range(0, 0, 2, 2)], 2)).toEqual({runs: [
      {row: 0, startCol: 0, endCol: 2, format: fill("#ffff00")},
      {row: 1, startCol: 0, endCol: 2, format: fill("#ffff00")},
    ], exceeded: true});
  } finally {runtime.dispose();}
});
it("unions overlapping repeat ranges into exactly three maximal row runs", () => {
  const doc = document(); doc.sheets[sheetId].columnFormats = [{start: 0, end: 2, format: {bgColor: "#ffff00"}}];
  const runtime = load(doc);
  try {expect(runtime.snapshot().axisFormatRuns(sheetId, [range(0, 0, 2, 2), range(0, 0, 0, 2)], 3)).toEqual({runs: [
    {row: 0, startCol: 0, endCol: 2, format: fill("#ffff00")},
    {row: 1, startCol: 0, endCol: 2, format: fill("#ffff00")},
    {row: 2, startCol: 0, endCol: 2, format: fill("#ffff00")},
  ], exceeded: false});} finally {runtime.dispose();}
});
it("returns an empty 10k-row read with bounded steps when axes are absent or outside it", () => {
  for (const columnFormats of [undefined, [{start: 25, end: 25, format: {bold: true}}]]) {
    const budget = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxExpressionSteps: 10});
    expect(readAxisFormatRuns({cells: null, columnFormats}, [range(0, 0, 9999, 2)], 10, budget)).toEqual({runs: [], exceeded: false});
    expect(budget.remaining("maxExpressionSteps")).toBeGreaterThanOrEqual(7);
  }
});
it("keeps sorted maximal stretches across authored masks and disjoint range bands", () => {
  const doc = document(), sheet = doc.sheets[sheetId];
  sheet.columnFormats = [{start: 0, end: 5, format: {bgColor: "#ffff00"}}];
  sheet.cells = [{row: 1, col: 2, data: {content: {kind: "literal", input: "", value: null}, format: {}}}];
  const runtime = load(doc);
  try {expect(runtime.snapshot().axisFormatRuns(sheetId, [range(1, 3, 2, 5), range(0, 0, 1, 3)], 10)).toEqual({runs: [
    {row: 0, startCol: 0, endCol: 3, format: fill("#ffff00")},
    {row: 1, startCol: 0, endCol: 1, format: fill("#ffff00")},
    {row: 1, startCol: 3, endCol: 5, format: fill("#ffff00")},
    {row: 2, startCol: 3, endCol: 5, format: fill("#ffff00")},
  ], exceeded: false});} finally {runtime.dispose();}
});
it("validates local bounds and run limits and allows a zero remaining allowance", () => {
  const doc = document(); doc.sheets[sheetId].rowFormats = [{start: 0, end: 0, format: {bold: true}}];
  const runtime = load(doc);
  try {
    for (const invalid of [-1, 0.5, Infinity, NaN]) expect(() => runtime.snapshot().axisFormatRuns(sheetId, [range(0, 0)], invalid)).toThrow("nonnegative");
    expect(() => runtime.snapshot().axisFormatRuns(sheetId, [{...range(0, 0), sheet: "Other"}], 1)).toThrow("local");
    expect(() => runtime.snapshot().axisFormatRuns(sheetId, [range(10000, 0)], 1)).toThrow();
    expect(runtime.snapshot().axisFormatRuns(sheetId, [range(0, 0)], 0)).toEqual({runs: [], exceeded: true});
  } finally {runtime.dispose();}
});
it("coalesces adjacent axis bases that resolve to the same literal format", () => {
  const doc = document(); doc.sheets[sheetId].columnFormats = [
    {start: 0, end: 0, format: {bgColor: {kind: "theme", slot: "lt1"}}},
    {start: 1, end: 1, format: {bgColor: "#ffffff"}},
  ];
  const runtime = load(doc);
  try {expect(runtime.snapshot().axisFormatRuns(sheetId, [range(0, 0, 0, 1)], 1)).toEqual({runs: [
    {row: 0, startCol: 0, endCol: 1, format: fill("#ffffff")},
  ], exceeded: false});} finally {runtime.dispose();}
});
