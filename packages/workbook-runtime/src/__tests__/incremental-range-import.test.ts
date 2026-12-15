import {expect, it, vi} from "vitest";
import {createWorkbookRangeDocumentImportTask, importWorkbookRangeDocument, exportWorkbookRangeDocument} from "../index";
import * as content from "../model/document-content";
const fixture = () => ({range: {start: {row: 0, col: 0}, end: {row: 0, col: 3}}, sheet: {
  id: "sheet-1", name: "Sheet1", gridRows: 1, gridCols: 4, borderEdges: {},
  cells: Array.from({length: 4}, (_, col) => ({row: 0, col, data: {content: {kind: "literal", input: String(col), value: String(col)}}})),
}});

it("decodes only the requested records and returns the same validated source as direct import", () => {
  const input = fixture(), parse = vi.spyOn(content, "decodeDocumentContentFields");
  try {
    expect(() => createWorkbookRangeDocumentImportTask(input, {maxMaterializedCells: 1})).toThrow("maxMaterializedCells");
    expect(parse).not.toHaveBeenCalled();
    const task = createWorkbookRangeDocumentImportTask(input);
    expect(parse).not.toHaveBeenCalled();
    expect(task.prepareNext(2)).toBe(false);
    expect(parse).toHaveBeenCalledTimes(2);
    expect(task.prepareNext(2)).toBe(true);
    expect(parse).toHaveBeenCalledTimes(4);
    const source = task.finish();
    expect(task.finish()).toBe(source);
    expect(task.prepareNext(1)).toBe(true);
    expect(parse).toHaveBeenCalledTimes(4);
    expect(exportWorkbookRangeDocument(source)).toEqual(exportWorkbookRangeDocument(importWorkbookRangeDocument(input)));
  } finally {parse.mockRestore();}
});

it("rejects invalid work sizes without advancing and never exposes a partially decoded failing source", () => {
  const input = fixture();
  input.sheet.cells[2].data.content.kind = "invalid";
  const task = createWorkbookRangeDocumentImportTask(input);
  for (const count of [0, -1, 1.5, Infinity, NaN]) expect(() => task.prepareNext(count)).toThrow("positive safe integer");
  expect(task.prepareNext(2)).toBe(false);
  expect(() => task.prepareNext(1)).toThrow();
  expect(() => task.finish()).toThrow();
  expect(() => task.prepareNext(1)).toThrow();
  expect(() => importWorkbookRangeDocument(input)).toThrow();
});

it("rejects malformed first coordinates and accessors through both import entry points", () => {
  for (const load of [createWorkbookRangeDocumentImportTask, importWorkbookRangeDocument]) {
    const outside = fixture(); outside.sheet.cells[0].col = 4;
    expect(() => load(outside)).toThrow("outside");
    const accessor = fixture(), getter = vi.fn(() => "hostile");
    Object.defineProperty(accessor.sheet.cells[0].data.content, "input", {get: getter});
    expect(() => load(accessor)).toThrow();
    expect(getter).not.toHaveBeenCalled();
  }
});
