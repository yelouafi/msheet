import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {readRangeCopySource} from "../range-copy-source";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";
import {preparePasteSpecialCells, type PasteSpecialCellOptions} from "../features/paste-special-cells";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const id = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const options: PasteSpecialCellOptions = {mode: "values", operation: "none", transpose: false, skipBlanks: false};
const content = (value: string): AuthoredCell["content"] => ({kind: "literal", input: value, value});

it("tiles transposed captured regions without writing gaps and preserves destination annotations", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 30}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "3"}, {row: 0, col: 1, input: "=A1*2"},
    {row: 2, col: 0, input: "7"}, {row: 2, col: 1, input: "=A3*2"}]});
  const captured = runtime.snapshot();
  const sources = [range(0, 0, 0, 1), range(2, 0, 2, 1)].map(area => readRangeCopySource(captured.captureRange(id, area)));
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "100"}]});
  const destination = new CellEditor<AuthoredCell>(null);
  const retained: AuthoredCell = {content: content("old"), format: {italic: true}, note: {author: "Ada", text: "keep"},
    hyperlink: {kind: "external", target: "https://example.org"}};
  destination.set(5, 4, retained); destination.set(5, 5, {content: content("gap")});
  const original = destination.finish().cells;
  const result = preparePasteSpecialCells({sources, destination: original, target: range(5, 4, 8, 9),
    options: {...options, transpose: true}, readDestinationValue: () => null}, budget());
  expect(result.affected).toHaveLength(16);
  expect(readStoredCell(result.cells, 5, 4)).toMatchObject({value: {...retained, content: {kind: "literal", value: {kind: "number", value: 3}, input: "3"}}});
  expect(readStoredCell(result.cells, 6, 4)).toMatchObject({value: {content: {value: {value: 6}}}});
  expect(readStoredCell(result.cells, 8, 9)).toMatchObject({value: {content: {value: {value: 14}}}});
  expect(readStoredCell(result.cells, 5, 5)).toEqual(readStoredCell(original, 5, 5));
  expect(readStoredCell(original, 5, 4)).toMatchObject({value: retained});
});

it("translates formula offsets after transposition while preserving destination metadata", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "3"}, {row: 0, col: 1, input: "=A1+$A$1"}]});
  const source = readRangeCopySource(runtime.snapshot().captureRange(id, range(0, 0, 0, 1)));
  const result = preparePasteSpecialCells({sources: [source], destination: null, target: range(3, 3, 4, 3),
    options: {...options, mode: "formula", transpose: true}, readDestinationValue: () => null}, budget());
  expect(readStoredCell(result.cells, 4, 3)).toMatchObject({value: {content: {kind: "formula", formula: "=C5+$A$1"}}});
});

it("skip blanks retains false, empty strings and formulas returning empty strings", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "FALSE"}, {row: 1, col: 0, input: '=""'}]});
  const source = readRangeCopySource(runtime.snapshot().captureRange(id, range(0, 0, 2, 0)));
  const destination = new CellEditor<AuthoredCell>(null);
  for (let row = 5; row < 8; row++) destination.set(row, 0, {content: content("old")});
  const result = preparePasteSpecialCells({sources: [source], destination: destination.finish().cells, target: range(5, 0, 7, 0),
    options: {...options, skipBlanks: true}, readDestinationValue: () => null}, budget());
  expect(result.affected).toEqual([{row: 5, col: 0}, {row: 6, col: 0}]);
  expect(readStoredCell(result.cells, 5, 0)).toMatchObject({value: {content: {value: false}}});
  expect(readStoredCell(result.cells, 6, 0)).toMatchObject({value: {content: {value: ""}}});
  expect(readStoredCell(result.cells, 7, 0)).toMatchObject({value: {content: content("old")}});
});

it("formats replace only the format and ignore arithmetic options", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  const source = readRangeCopySource(runtime.snapshot().captureRange(id, range(0, 0)));
  const destination = new CellEditor<AuthoredCell>(null);
  destination.set(2, 2, {content: content("keep"), format: {bold: true}, note: {author: "Ada", text: "keep"}});
  const result = preparePasteSpecialCells({sources: [source], defaultTextColor: runtime.snapshot().document().defaultTextColor, destination: destination.finish().cells, target: range(2, 2),
    options: {...options, mode: "formats", operation: "add"}, readDestinationValue: () => {throw new Error("Should not read value");}}, budget());
  expect(readStoredCell(result.cells, 2, 2)).toEqual({present: true, value: {content: content("keep"), note: {author: "Ada", text: "keep"}}});
});

it.each([['add', 12], ['subtract', 8], ['multiply', 20], ['divide', 5]] as const)("applies %s to original destination and captured values", async (operation, expected) => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "=1+1"}]});
  const source = readRangeCopySource(runtime.snapshot().captureRange(id, range(0, 0)));
  const result = preparePasteSpecialCells({sources: [source], destination: null, target: range(2, 2),
    options: {...options, operation}, readDestinationValue: () => ({kind: "number", value: 10})}, budget());
  expect(readStoredCell(result.cells, 2, 2)).toMatchObject({value: {content: {kind: "literal", value: {kind: "number", value: expected}}}});
});

it("rejects missing copy-time values and invalid geometry, and bounds tiled work", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  const source = readRangeCopySource(runtime.snapshot().captureRange(id, range(0, 0, 1, 0)));
  const input = {sources: [source], destination: null, target: range(2, 2, 3, 2), options, readDestinationValue: () => null};
  expect(() => preparePasteSpecialCells({...input, sources: [{...source, values: undefined}]}, budget())).toThrow(/copy-time/);
  expect(() => preparePasteSpecialCells({...input, target: range(2, 2, 4, 2)}, budget())).toThrow(/complete source tiles/);
  expect(() => preparePasteSpecialCells({...input, sources: [source, source]}, budget())).toThrow(/overlap/);
  expect(() => preparePasteSpecialCells({...input, target: range(2, 2, 999999, 2)}, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 5})))).toThrow(/limit exceeded/);
  const divided = preparePasteSpecialCells({...input, options: {...options, operation: "divide"}, readDestinationValue: () => ({kind: "number", value: 1})}, budget());
  expect(readStoredCell(divided.cells, 2, 2)).toMatchObject({value: {content: {value: {kind: "error", type: ErrorType.DIV0}}}});
});

it("materializes spill children and preserves formula-looking strings as literals", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: '="=A1"'}, {row: 1, col: 0, input: "={1;2}"}]});
  const snapshot = runtime.snapshot();
  const source = readRangeCopySource(snapshot.captureRange(id, range(0, 0, 2, 0)));
  const result = preparePasteSpecialCells({sources: [source], destination: null, target: range(5, 0, 7, 0), options,
    readDestinationValue: () => null}, budget());
  expect(readStoredCell(result.cells, 5, 0)).toMatchObject({value: {content: {kind: "literal", input: "=A1", value: "=A1"}}});
  expect(readStoredCell(result.cells, 7, 0)).toMatchObject({value: {content: {kind: "literal", value: {kind: "number", value: 2}}}});
  expect(runtime.snapshot()).toBe(snapshot);
});

it.each([
  {input: "text", left: {kind: "number" as const, value: 1}, operation: "add" as const, error: ErrorType.VALUE},
  {input: "2", left: {kind: "number" as const, value: Number.MAX_VALUE}, operation: "multiply" as const, error: ErrorType.NUM},
  {input: "2", left: {kind: "error" as const, type: ErrorType.REF, message: "Original error"}, operation: "add" as const, error: ErrorType.REF},
])("preserves spreadsheet arithmetic errors: $error", async ({input, left, operation, error}) => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input}]});
  const source = readRangeCopySource(runtime.snapshot().captureRange(id, range(0, 0)));
  const result = preparePasteSpecialCells({sources: [source], destination: null, target: range(2, 2),
    options: {...options, operation}, readDestinationValue: () => left}, budget());
  expect(readStoredCell(result.cells, 2, 2)).toMatchObject({value: {content: {value: {kind: "error", type: error}}}});
});

it("values retain the source literal's parsing metadata without replacing destination formatting", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "12.50%"}]});
  const source = readRangeCopySource(runtime.snapshot().captureRange(id, range(0, 0)));
  const original = readStoredCell<AuthoredCell>(source.sheet.cells, 0, 0);
  expect(original).toMatchObject({value: {content: {source: {kind: "number", isPercent: true}}}});
  const destination = new CellEditor<AuthoredCell>(null);
  destination.set(2, 2, {content: content("old"), format: {italic: true}});
  const result = preparePasteSpecialCells({sources: [source], defaultTextColor: runtime.snapshot().document().defaultTextColor, destination: destination.finish().cells, target: range(2, 2), options,
    readDestinationValue: () => null}, budget());
  expect(readStoredCell(result.cells, 2, 2)).toEqual({present: true, value: {content: original.present ? original.value.content : null, format: {italic: true}}});
});
