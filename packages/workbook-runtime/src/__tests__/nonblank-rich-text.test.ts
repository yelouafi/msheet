import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {CellEditor} from "../internal/cell-store";
import * as cellFields from "../internal/cell-field";
import {createNonBlankCellFilter} from "../nonblank-cell-filter";
import {createUnmeteredBudget} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";

it("reads each numeric fixture content kind once and never reads runs for non-text cells on a cold scan", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 0; row < 16; row++) {
    editor.set(row, 0, {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}});
    editor.set(row, 1, {content: {kind: "formula", formula: "A1"}});
  }
  const source = {cells: editor.finish().cells, calculated: null};
  const read = vi.spyOn(cellFields, "readDataField");
  try {
    const filter = createNonBlankCellFilter(source, {multilineText: true, richText: true}, createUnmeteredBudget(), {rows: 16, columns: 2});
    expect([...filter.cells(0, 0, 0, 15, 1)]).toEqual([]);
    // Field access volume is the cold-scan cost contract, independent of timing.
    expect(read.mock.calls.filter(([, path]) => path.join(".") === "content.kind")).toHaveLength(32);
    expect(read.mock.calls.filter(([, path]) => path.join(".") === "content.runs")).toEqual([]);
  } finally {read.mockRestore();}
});

it("finds only authored rich literals in loaded packed pages and after a copy edit, independently of cached flagless queries", async () => {
  const seed = createWorkbookRuntime({rows: 32, cols: 4}, () => {});
  await seed.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 16}, (_, row) => ({row, col: 0, input: "ab"}))});
  const document = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  document.sheets["sheet-1"].cells = Array.from({length: 16}, (_, row) => ({row, col: 0, data: {content: {
    kind: "literal", input: "ab", value: "ab", source: {kind: "text"},
    ...(row === 2 ? {runs: [{text: "a", font: {fontSize: 20}}, {text: "b"}]} : {}),
  }}}));
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "strict"}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    const ranges = [{start: {row: 0, col: 0}, end: {row: 31, col: 3}}];
    let snapshot = runtime.snapshot();
    const query = (richText = false) => snapshot.nonBlankCells("sheet-1", ranges, undefined,
      {formatFields: ["wrapStyle", "fontSize"], multilineText: true, multilineDisplayFormat: true, richText})
      .map(({row, col, cell}) => [row, col, cell.richText]);
    expect(query()).toEqual([]);
    expect(query(true)).toEqual([[2, 0, [{text: "a", font: {fontSize: 20}}, {text: "b"}]]]);
    const a3 = [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}];
    expect(snapshot.nonBlankCells("sheet-1", a3, undefined, {richText: true})).toEqual([
      {row: 2, col: 0, cell: {input: "ab", value: "ab", source: {kind: "text"},
        richText: [{text: "a", font: {fontSize: 20}}, {text: "b"}]}},
    ]);
    expect(snapshot.nonBlankCells("sheet-1", a3, undefined, {})).toEqual([]);
    expect((await runtime.execute({kind: "range.copy", sourceSheetId: "sheet-1", sourceRange: {start: {row: 2, col: 0}, end: {row: 2, col: 0}},
      targetSheetId: "sheet-1", targetStart: {row: 20, col: 1}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 21, col: 1, input: '= "ab"'}]})).status).toBe("committed");
    snapshot = runtime.snapshot();
    expect(query()).toEqual([]);
    expect(query(true)).toEqual([
      [2, 0, [{text: "a", font: {fontSize: 20}}, {text: "b"}]],
      [20, 1, [{text: "a", font: {fontSize: 20}}, {text: "b"}]],
    ]);
    expect(runtime.snapshot().document().sheets["sheet-1"].cells).toHaveLength(18);
  } finally {runtime.dispose();}
});
