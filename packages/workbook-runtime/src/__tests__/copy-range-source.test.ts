import {expect, it} from "vitest";
import {prepareCopyRangeSource} from "../features/copy-range-source";
import {copyRangeCells} from "../features/copy-range-cells";
import {CellEditor, readStoredCell, storedCells, type CellStore} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";
import type {GeneratedCell} from "../model/generated-sheet";
const budget = () => createCalculationBudget(resolveCalculationLimits());
function store<T>(entries: [number, number, T][]): CellStore<T> {const editor = new CellEditor<T>(null); for (const [r, c, value] of entries) editor.set(r, c, value); return editor.finish().cells;}
const read = (cells: CellStore<AuthoredCell>, row: number) => {const cell = readStoredCell(cells, row, 0); return cell.present ? cell.value : undefined;};
const grid = {rows: 1000000, cols: 20};
it("materializes isolated spill children but leaves children blank when copying their formula anchor", () => {
  const cells = store<AuthoredCell>([[0, 0, {content: {kind: "formula", formula: "=SEQUENCE(2)"}}],
    [1, 0, {content: {kind: "literal", value: null, input: ""}, note: {author: "Ada", text: "child"}}]]);
  const calculated = store<CalculatedCell>([[0, 0, {value: {kind: "number", value: 1}, spill: {kind: "anchor", width: 1, height: 2}}],
    [1, 0, {value: {kind: "number", value: 2}, spill: {kind: "child", anchor: {row: 0, col: 0}}}]]);
  const input = {...grid, cells, calculated}, bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}};
  const complete = prepareCopyRangeSource(input, bounds, budget());
  expect(read(complete, 0)?.content).toEqual(read(cells, 0)?.content);
  expect(read(complete, 1)?.content).toEqual({kind: "literal", value: null, input: ""});
  const partial = prepareCopyRangeSource(input, {...bounds, topLeft: bounds.bottomRight}, budget());
  expect(read(partial, 1)).toEqual({content: {kind: "literal", value: {kind: "number", value: 2}, input: "2"}, note: {author: "Ada", text: "child"}});
  const copied = copyRangeCells({...grid, name: "Sheet", cells: partial}, {...grid, cells: null}, {...bounds, topLeft: bounds.bottomRight}, {row: 10, col: 0}, budget());
  expect(read(copied.cells, 10)).toEqual(read(partial, 1));
  expect(read(cells, 1)?.content).toMatchObject({value: null});
});
it("copies generated values and formats, masking authored input beneath blank Pivot coverage sparsely", () => {
  const cells = store<AuthoredCell>([[999999, 0, {content: {kind: "formula", formula: "=1/0"}, format: {bold: true}}]]);
  const generated = {cells: store<GeneratedCell>([[0, 0, {pivotId: "p", value: {kind: "number", value: 2}, displayFormat: "0.00"}]]),
    regions: [{sheetId: "s", anchor: {row: 0, col: 0}, range: {start: {row: 0, col: 0}, end: {row: 999999, col: 0}}, width: 1, height: 1000000}]};
  const input = {...grid, cells, calculated: null, generated}, bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 999999, col: 0}};
  const result = prepareCopyRangeSource(input, bounds, createCalculationBudget(resolveCalculationLimits({maxCellReads: 20, maxMaterializedCells: 2})));
  expect(read(result, 0)).toEqual({content: {kind: "literal", input: "2", value: {kind: "number", value: 2}}, format: {displayFormat: "0.00"}});
  expect(read(result, 999999)).toEqual({content: {kind: "literal", value: null, input: ""}, format: {bold: true}});
  expect(() => prepareCopyRangeSource(input, bounds, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow(/limit/);
  expect(read(cells, 999999)?.content).toMatchObject({kind: "formula"});
});
it("generated display formats retain the source R1 fill during capture", () => {
  const generated = {cells: store<GeneratedCell>([[0, 0, {pivotId: "p", value: {kind: "number", value: 0.5}, displayFormat: "0%"}]]), regions: []};
  const result = prepareCopyRangeSource({...grid, cells: null, calculated: null, generated, columnFormats: [{start: 0, end: 0, format: {bgColor: "#ffff00"}}]},
    {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}, budget());
  expect(read(result, 0)).toEqual({content: {kind: "literal", input: "0.5", value: {kind: "number", value: 0.5}}, format: {bgColor: "#ffff00", displayFormat: "0%"}});
  expect([...storedCells(result)]).toHaveLength(1);
});
