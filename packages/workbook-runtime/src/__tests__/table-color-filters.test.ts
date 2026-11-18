import {createCandidateFormatReader} from "../create-candidate-format-reader";
import {createFormulaEnvironment} from "../formula-environment";
import {concreteEffectiveFormat} from "../model/resolved-format";
import { expect, it } from "vitest";
import type { SpreadsheetTable, WorksheetFilterCriterion } from "@msheet/core/types";
import { TABLE_BANDED_ROW_FILL } from "@msheet/core/table-cell-style";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { ownData } from "../internal/owned-data";
import { prepareFilterVisibility } from "./helpers/filter-visibility";
import { prepareTableCellFormats } from "../features/table-cell-formats";
import { prepareTableRangeFilter } from "../features/table-range-filter";
import { prepareRowSortPlan } from "../features/row-sort-plan";
import { readStoredCell } from "../internal/cell-store";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const range = {start: {row: 0, col: 0}, end: {row: 4, col: 0}};

it("settles color filtering after table-style changes and restores exact history", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, ...[1, 2, 3, 4].map(row => ({row, col: 0, input: `${row}`})),
  ]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: range.start, end: range.end});
  expect(await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId: "sheet-1", tableId: "table-1"},
    criteria: {0: {type: "color", target: "bgColor", color: TABLE_BANDED_ROW_FILL}}})).toMatchObject({status: "committed"});
  expect(runtime.read().state.calculation.filteredRows["sheet-1"]).toEqual({2: true, 4: true});
  await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 1, col: 0, format: {bgColor: "#ff0000"}}]});
  const before = runtime.read().state;
  expect(before.calculation.filteredRows["sheet-1"]).toEqual({1: true, 2: true, 4: true});
  const changed = await runtime.execute({kind: "table.setStyle", tableId: "table-1", options: {bandedRows: false}});
  expect(changed.status).toBe("committed"); if (changed.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.calculation.filteredRows["sheet-1"]).toEqual({1: true, 2: true, 3: true, 4: true});
  await runtime.restore(changed.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(changed.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it.each([
  {type: "color", target: "bgColor", color: TABLE_BANDED_ROW_FILL},
  {type: "color", target: "bgColor"},
  {type: "color", target: "textColor", color: "#ff0000"},
  {type: "compound", operator: "and", criteria: [{type: "color", target: "bgColor", color: TABLE_BANDED_ROW_FILL}, {type: "greaterThan", value: 1}]},
] satisfies WorksheetFilterCriterion[])("preserves color membership after table formats and filter ownership are materialized: %j", async criterion => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [0, 1, 2, 3, 4].map(row => ({row, col: 0, input: `${row}`}))});
  await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 1, col: 0, format: {bgColor: "#ff0000", textColor: "#ff0000"}}]});
  const sheet = runtime.read().state.document.sheets["sheet-1"];
  const table = ownData<SpreadsheetTable>({id: "t", name: "Sales", sheetId: sheet.id, range, hasHeaders: false, showTotals: true,
    columns: [{id: "amount", name: "Amount", index: 0}], filter: {criteria: {0: criterion}}});
  const before = prepareFilterVisibility({sheet, tables: [table], calculated: null, previous: {}}, budget());
  const formats = prepareTableCellFormats(table, sheet.cells, "reveal", budget());
  const filter = prepareTableRangeFilter(table, {rows: sheet.gridRows, cols: sheet.gridCols}, budget())!;
  const converted = {...sheet, cells: formats.cells, filters: {converted: filter}};
  expect(prepareFilterVisibility({sheet: converted, tables: [], calculated: null, previous: {}}, budget())).toEqual(before);
  expect(before[4]).toBeUndefined(); // The totals row is never a data record.
});

it("ignores style from other sheets and includes local table styles in range color filters", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), sheet = runtime.read().state.document.sheets["sheet-1"];
  const filtered = {...sheet, filters: {region: {range, hasHeaders: true, hasTotals: false,
    criteria: {0: {type: "color" as const, target: "bgColor" as const, color: TABLE_BANDED_ROW_FILL}}}}};
  const table = ownData<SpreadsheetTable>({id: "t", name: "Sales", sheetId: "other", range, hasHeaders: true,
    columns: [{id: "amount", name: "Amount", index: 0}]});
  expect(prepareFilterVisibility({sheet: filtered, tables: [table], calculated: null, previous: {}}, budget())).toEqual({1: true, 2: true, 3: true, 4: true});
  expect(prepareFilterVisibility({sheet: filtered, tables: [{...table, sheetId: sheet.id}], calculated: null, previous: {}}, budget())).toEqual({2: true, 4: true});
});

it("captures table colors for sorting and preserves the same ordering after materialization", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [0, 1, 2, 3, 4].map(row => ({row, col: 0, input: `${row}`}))});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: range.start, end: range.end});
  const before = runtime.read().state, sheet = before.document.sheets["sheet-1"], table = before.document.tables["table-1"];
  const input = {range: {start: {row: 1, col: 0}, end: range.end}, grid: {rows: sheet.gridRows, cols: sheet.gridCols},
    keys: [{kind: "color" as const, col: 0, target: "bgColor" as const, color: TABLE_BANDED_ROW_FILL}],
    visibleRows: [1, 2, 3, 4], locale: "en-US", cells: sheet.cells, calculated: null, tables: [table]};
  const reader = createCandidateFormatReader(before, createFormulaEnvironment([]), budget());
  const readEffectiveFormat = (row: number, col: number) => concreteEffectiveFormat(reader.read(sheet.id, {row, col}));
  const plan = prepareRowSortPlan({...input, readEffectiveFormat}, budget());
  expect(plan.sourceRows).toEqual([1, 3, 2, 4]);
  const formatted = prepareTableCellFormats(table, sheet.cells, "reveal", budget());
  const converted = ownData({...before, document: {...before.document, tables: {}, sheets: {...before.document.sheets, [sheet.id]: {...sheet, cells: formatted.cells}}}});
  const convertedReader = createCandidateFormatReader(converted, createFormulaEnvironment([]), budget());
  expect([1, 2, 3, 4].map(row => convertedReader.read(sheet.id, {row, col: 0}).format?.bgColor)).toEqual([{hex: "#eef7fb"}, undefined, {hex: "#eef7fb"}, undefined]);
  expect(prepareRowSortPlan({...input, readEffectiveFormat: (row, col) => concreteEffectiveFormat(convertedReader.read(sheet.id, {row, col})), tables: [], cells: formatted.cells}, budget()).sourceRows).toEqual([1, 3, 2, 4]);
  expect(await runtime.execute({kind: "table.sort", tableId: table.id, keys: input.keys})).toMatchObject({status: "committed"});
  expect([1, 2, 3, 4].map(row => readStoredCell(runtime.read().state.document.sheets[sheet.id].cells, row, 0)))
    .toMatchObject(plan.sourceRows.map(value => ({value: {content: {value: {value}}}})));
});
