import {expect, it} from "vitest";
import {readOoxmlArchive} from "@msheet/ooxml";
import {labelToCoord} from "@msheet/core/cell-address";
import {writeXlsx, readXlsx, type XlsxCoreWorksheetRecord} from "@msheet/xlsx";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const sheetId = "sheet-1";
const target = "https://example.test/X";
const clippingWarning = {code: "hyperlinks", sheetName: "Sheet1",
  message: "Hyperlinks covering whole rows or columns were applied only to cells inside the imported grid."};
const evaluation = {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42};
function link(ref: string, destination = target) {
  const [start, end = start] = ref.split(":").map(label => labelToCoord(label)!);
  return {range: {start, end}, externalTarget: destination};
}
async function fixture(overrides: Partial<XlsxCoreWorksheetRecord> = {}) {
  return writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [{name: "Sheet1", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], merges: [],
      cells: Array.from({length: 9}, (_, index) => ({row: Math.floor(index / 3), col: index % 3,
        value: {kind: "number" as const, value: 1}})), ...overrides}]});
}
const parse = (bytes: Uint8Array) => parseRuntimeXlsxWorkbook(bytes, {}, evaluation);

it.each([
  {name: "H1 whole column", ref: "G1:G1048576", grid: [100, 26], count: 100, first: [0, 6], last: [99, 6], outside: [100, 6]},
  {name: "H2 whole row", ref: "A5:XFD5", grid: [100, 26], count: 26, first: [4, 0], last: [4, 25], outside: [4, 26]},
  {name: "H2 whole sheet", ref: "A1:XFD1048576", grid: [100, 26], count: 2600, first: [0, 0], last: [99, 25], outside: [100, 0]},
  {name: "H7 edge start grows rows", ref: "G200:G1048576", grid: [200, 26], count: 1, first: [199, 6], last: [199, 6], outside: [200, 6]},
  {name: "edge column keeps finite cross-axis growth", ref: "AB1:AB1048576", grid: [100, 28], count: 100, first: [0, 27], last: [99, 27], outside: [100, 27]},
  {name: "edge start grows columns", ref: "AB5:XFD5", grid: [100, 28], count: 1, first: [4, 27], last: [4, 27], outside: [4, 28]},
])("$name clips to the final grid and loads", async ({ref, grid, count, first, last, outside}) => {
  const imported = await parse(await fixture({hyperlinks: [link(ref)]}));
  const sheet = imported.document.sheets[sheetId];
  expect([sheet.gridRows, sheet.gridCols]).toEqual(grid);
  const linked = sheet.cells.filter(cell => cell.data.hyperlink).sort((a, b) => a.row - b.row || a.col - b.col);
  expect(linked).toHaveLength(count);
  const width = last[1] - first[1] + 1;
  expect(linked.map(cell => [cell.row, cell.col, cell.data.hyperlink])).toEqual(Array.from({length: count}, (_, index) =>
    [first[0] + Math.floor(index / width), first[1] + index % width, {kind: "external", target}]));
  for (const [row, col] of [first, last]) {
    expect(linked.find(cell => cell.row === row && cell.col === col)?.data.hyperlink).toEqual({kind: "external", target});
  }
  expect(sheet.cells.find(cell => cell.row === outside[0] && cell.col === outside[1])?.data.hyperlink).toBeUndefined();
  expect(imported.warnings).toEqual([clippingWarning]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {
    try {
      expect(loaded.runtime.snapshot().document().sheets[sheetId]).toMatchObject({gridRows: grid[0], gridCols: grid[1]});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: first[0], col: first[1]})?.hyperlink).toEqual({kind: "external", target});
    } finally {loaded.runtime.dispose();}
  }
});

it("H3 finite beyond-grid hyperlink grows to 500 without clipping", async () => {
  const imported = await parse(await fixture({hyperlinks: [link("G1:G500")]}));
  const sheet = imported.document.sheets[sheetId], linked = sheet.cells.filter(cell => cell.data.hyperlink).sort((a, b) => a.row - b.row || a.col - b.col);
  expect([sheet.gridRows, sheet.gridCols]).toEqual([500, 26]);
  expect(linked).toHaveLength(500);
  expect(linked.map(cell => [cell.row, cell.col, cell.data.hyperlink])).toEqual(
    Array.from({length: 500}, (_, row) => [row, 6, {kind: "external", target}]));
  expect(sheet.cells.find(cell => cell.row === 500 && cell.col === 6)).toBeUndefined();
  expect(imported.warnings).toEqual([]);
});

it("H4 internal-location whole-column link uses the same clipping", async () => {
  const {range} = link("G1:G1048576");
  const imported = await parse(await fixture({hyperlinks: [{range, location: "Sheet1!A1"}]}));
  const sheet = imported.document.sheets[sheetId], linked = sheet.cells.filter(cell => cell.data.hyperlink).sort((a, b) => a.row - b.row || a.col - b.col);
  expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 26]);
  expect(linked).toHaveLength(100);
  expect(linked.map(cell => [cell.row, cell.col, cell.data.hyperlink])).toEqual(Array.from({length: 100}, (_, row) => [row, 6,
    {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}}]));
  expect(sheet.cells.find(cell => cell.row === 100 && cell.col === 6)).toBeUndefined();
  expect(imported.warnings).toEqual([clippingWarning]);
});

it("H5 data to row 300 fixes the grid before hyperlink expansion", async () => {
  const imported = await parse(await fixture({cells: [{row: 299, col: 0, value: {kind: "number", value: 1}}],
    hyperlinks: [link("G1:G1048576")]}));
  const sheet = imported.document.sheets[sheetId], linked = sheet.cells.filter(cell => cell.data.hyperlink).sort((a, b) => a.row - b.row || a.col - b.col);
  expect([sheet.gridRows, sheet.gridCols]).toEqual([300, 26]);
  expect(linked).toHaveLength(300);
  expect(linked.map(cell => [cell.row, cell.col, cell.data.hyperlink])).toEqual(
    Array.from({length: 300}, (_, row) => [row, 6, {kind: "external", target}]));
  expect(sheet.cells.find(cell => cell.row === 300 && cell.col === 6)).toBeUndefined();
  expect(imported.warnings).toEqual([clippingWarning]);
});

it("H6 exports exactly 100 single-cell records and reimports equally", async () => {
  const imported = await parse(await fixture({hyperlinks: [link("G1:G1048576")]}));
  const exported = await serializeRuntimeXlsxWorkbook(imported.document);
  const raw = await readXlsx(exported.bytes), records = raw.workbook.sheets[0].hyperlinks!;
  expect(records).toHaveLength(100);
  expect([...records].sort((a, b) => a.range.start.row - b.range.start.row)).toEqual(Array.from({length: 100}, (_, row) => ({
    range: {start: {row, col: 6}, end: {row, col: 6}}, externalTarget: target})));
  const reopened = await parse(exported.bytes);
  expect(reopened.document).toEqual(imported.document);
  expect(reopened.warnings).toEqual([]);
  const reexported = await serializeRuntimeXlsxWorkbook(reopened.document);
  expect((await readXlsx(reexported.bytes)).workbook.sheets[0].hyperlinks).toEqual(records);
});

it("H8 keeps 501 rows and Y at G501 (A2 start+1), treating adjacent records independently", async () => {
  const imported = await parse(await fixture({hyperlinks: [link("G1:G500"), link("G501:G1048576", "https://example.test/Y")]}));
  const sheet = imported.document.sheets[sheetId], linked = sheet.cells.filter(cell => cell.data.hyperlink).sort((a, b) => a.row - b.row || a.col - b.col);
  expect([sheet.gridRows, sheet.gridCols]).toEqual([501, 26]);
  expect(linked).toHaveLength(501);
  expect(linked.filter(cell => cell.data.hyperlink?.kind === "external" && cell.data.hyperlink.target === target)
    .map(cell => [cell.row, cell.col])).toEqual(Array.from({length: 500}, (_, row) => [row, 6]));
  expect(linked.filter(cell => cell.data.hyperlink?.kind === "external" && cell.data.hyperlink.target === "https://example.test/Y")
    .map(cell => [cell.row, cell.col])).toEqual([[500, 6]]);
  expect(sheet.cells.find(cell => cell.row === 501 && cell.col === 6)).toBeUndefined();
  expect(imported.warnings).toEqual([clippingWarning]);
});

it("deduplicates multiple clipped records to one warning per sheet", async () => {
  const imported = await parse(await fixture({hyperlinks: [link("G1:G1048576"), link("H1:H1048576")]}));
  expect(imported.document.sheets[sheetId].cells.filter(cell => cell.data.hyperlink)).toHaveLength(200);
  expect(imported.warnings).toEqual([clippingWarning]);
});

it.each([
  {name: "rows", frozenRows: 150, frozenColumns: 0, grid: [151, 26], split: 'ySplit="150"'},
  {name: "columns", frozenRows: 0, frozenColumns: 30, grid: [100, 31], split: 'xSplit="30"'},
  {name: "unfrozen", frozenRows: 0, frozenColumns: 0, grid: [100, 26], split: undefined},
])("F1 $name grows strictly beyond frozen panes and preserves export", async ({frozenRows, frozenColumns, grid, split}) => {
  const imported = await parse(await fixture({frozenRows, frozenColumns,
    cells: [{row: 9, col: 2, value: {kind: "number", value: 1}}]}));
  expect(imported.document.sheetOrder).toEqual([sheetId]);
  const sheet = imported.document.sheets[sheetId];
  expect([sheet.gridRows, sheet.gridCols, sheet.frozenRows, sheet.frozenColumns]).toEqual([...grid, frozenRows, frozenColumns]);
  expect(sheet.cells).toHaveLength(1);
  expect(imported.warnings).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {
    try {
      expect(loaded.runtime.snapshot().document().sheets[sheetId]).toMatchObject({gridRows: grid[0], gridCols: grid[1], frozenRows, frozenColumns});
    } finally {loaded.runtime.dispose();}
  }
  const exported = await serializeRuntimeXlsxWorkbook(imported.document);
  const archive = await readOoxmlArchive(exported.bytes);
  const xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
  if (split) expect(xml).toContain(split);
  else expect(xml).not.toContain("<pane");
  const reopened = await parse(exported.bytes);
  expect([reopened.document.sheets[sheetId].frozenRows, reopened.document.sheets[sheetId].frozenColumns]).toEqual([frozenRows, frozenColumns]);
  expect(reopened.warnings).toEqual([]);
});

it("does not warn when an edge record already fits the final grid", async () => {
  const imported = await parse(await fixture({hyperlinks: [link("XFD5:XFD5")]}));
  const sheet = imported.document.sheets[sheetId];
  expect([sheet.gridRows, sheet.gridCols]).toEqual([100, 16384]);
  expect(sheet.cells.filter(cell => cell.data.hyperlink).map(cell => [cell.row, cell.col, cell.data.hyperlink]))
    .toEqual([[4, 16383, {kind: "external", target}]]);
  expect(imported.warnings).toEqual([]);
});

it("enforces the cumulative expansion cap across whole-column links G and H at 60000 rows", async () => {
  await expect(parse(await fixture({
    cells: [{row: 59999, col: 0, value: {kind: "number", value: 1}}],
    hyperlinks: [link("G1:G1048576"), link("H1:H1048576")],
  }))).rejects.toMatchObject({code: "file-too-large",
    message: "Worksheet hyperlinks exceed the supported cell expansion limit."});
});

it("frozenRows 150 never shrinks data at row 300 and the runtime retains both", async () => {
  const imported = await parse(await fixture({frozenRows: 150,
    cells: [{row: 299, col: 0, value: {kind: "number", value: 42}}]}));
  const sheet = imported.document.sheets[sheetId];
  expect([sheet.gridRows, sheet.gridCols, sheet.frozenRows]).toEqual([300, 26, 150]);
  expect(sheet.cells).toHaveLength(1);
  expect(sheet.cells[0]).toMatchObject({row: 299, col: 0,
    data: {content: {kind: "literal", input: "42", value: {kind: "number", value: 42}}}});
  expect(imported.warnings).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {
    try {
      const snapshot = loaded.runtime.snapshot();
      expect(snapshot.document().sheets[sheetId]).toMatchObject({gridRows: 300, gridCols: 26, frozenRows: 150});
      expect(snapshot.document().sheets[sheetId].cells).toHaveLength(1);
      expect(snapshot.cell(sheetId, {row: 299, col: 0})).toMatchObject({input: "42", value: {kind: "number", value: 42}});
    } finally {loaded.runtime.dispose();}
  }
});

it("accepts exactly 100000 expanded hyperlink cells with one clipping warning", async () => {
  const imported = await parse(await fixture({
    cells: [{row: 99999, col: 0, value: {kind: "number", value: 1}}],
    hyperlinks: [link("G1:G1048576")],
  }));
  const sheet = imported.document.sheets[sheetId];
  expect([sheet.gridRows, sheet.gridCols]).toEqual([100000, 26]);
  expect(sheet.cells).toHaveLength(100001);
  const linked = sheet.cells.filter(cell => cell.data.hyperlink);
  expect(linked).toHaveLength(100000);
  expect(linked.filter(cell => cell.col === 6 && cell.data.hyperlink?.kind === "external"
    && cell.data.hyperlink.target === target)).toHaveLength(100000);
  expect(linked.find(cell => cell.row === 0)).toMatchObject({row: 0, col: 6,
    data: {hyperlink: {kind: "external", target}}});
  expect(linked.find(cell => cell.row === 99999)).toMatchObject({row: 99999, col: 6,
    data: {hyperlink: {kind: "external", target}}});
  expect(sheet.cells.find(cell => cell.row === 100000 && cell.col === 6)).toBeUndefined();
  expect(imported.warnings).toEqual([clippingWarning]);
});

it("does not warn for the single-cell row-edge link G1048576:G1048576", async () => {
  const imported = await parse(await fixture({hyperlinks: [link("G1048576:G1048576")]}));
  const sheet = imported.document.sheets[sheetId];
  expect([sheet.gridRows, sheet.gridCols]).toEqual([1048576, 26]);
  expect(sheet.cells).toHaveLength(10);
  expect(sheet.cells.filter(cell => cell.data.hyperlink).map(cell => [cell.row, cell.col, cell.data.hyperlink]))
    .toEqual([[1048575, 6, {kind: "external", target}]]);
  expect(imported.warnings).toEqual([]);
});

it.each([
  {name: "finite range", hyperlinks: [link("G1:G100001")], merges: []},
  {name: "full-height grid from a merge", hyperlinks: [link("G1:G1048576")],
    merges: [{start: {row: 0, col: 4}, end: {row: 1048575, col: 4}}]},
])("retains the expansion cap for $name", async overrides => {
  await expect(parse(await fixture(overrides))).rejects.toMatchObject({code: "file-too-large",
    message: "Worksheet hyperlinks exceed the supported cell expansion limit."});
});
