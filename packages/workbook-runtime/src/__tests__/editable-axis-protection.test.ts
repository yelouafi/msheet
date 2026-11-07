import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {CellEditor} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {checkEditableRangeProtection} from "../features/editable-range-protection";
const band = {start: {row: 0, col: 0}, end: {row: 999999, col: 16383}};
const budget = () => createCalculationBudget(resolveCalculationLimits({maxCellReads: 100, maxMaterializedCells: 100, maxDependencyEdges: 1000}));
it("covers a million-row band with axis runs, subtracts masking records, and unions open grants", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(100, 3, {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}, format: {}});
  const sheet = {cells: editor.finish().cells, columnFormats: [{start: 0, end: 16383, format: {locked: false}}],
    protection: {permissions: defaults}};
  expect(checkEditableRangeProtection({...sheet, cells: null}, band, budget())).toBeUndefined();
  expect(checkEditableRangeProtection(sheet, band, budget())).toMatchObject({status: "rejected", code: "worksheetProtected"});
  const open = {name: "Open", access: {kind: "open" as const}, ranges: [{start: {row: 100, col: 3}, end: {row: 100, col: 3}}]};
  expect(checkEditableRangeProtection({...sheet, protection: {...sheet.protection, editableRanges: [open]}}, band, budget())).toBeUndefined();
  expect([...sheet.columnFormats]).toEqual([{start: 0, end: 16383, format: {locked: false}}]);
});
it("row formats replace column locks, while own unlocked records and overlapping grants complete coverage", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(1, 0, {content: {kind: "literal", input: "", value: null}, format: {locked: false}});
  const small = {start: {row: 0, col: 0}, end: {row: 2, col: 1}};
  const sheet = {cells: editor.finish().cells, columnFormats: [{start: 0, end: 1, format: {locked: false}}],
    rowFormats: [{start: 1, end: 1, format: {bold: true}}], protection: {permissions: defaults}};
  expect(checkEditableRangeProtection(sheet, small, budget())).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(checkEditableRangeProtection({...sheet, protection: {...sheet.protection, editableRanges: [
    {name: "Open", access: {kind: "open"}, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 1}}]},
  ]}}, small, budget())).toBeUndefined();
  expect(checkEditableRangeProtection({...sheet, rowFormats: [{start: 0, end: 2, format: {locked: false}}], columnFormats: undefined}, small, budget())).toBeUndefined();
});

it("covers 100 separated row runs and open grants within a near-linear read budget", () => {
  const range = {start: {row: 0, col: 0}, end: {row: 199, col: 1}};
  const rowFormats = Array.from({length: 100}, (_, index) => ({start: index * 2, end: index * 2, format: {locked: false}}));
  const grants = Array.from({length: 100}, (_, index) => ({start: {row: index * 2 + 1, col: 1}, end: {row: index * 2 + 1, col: 1}}));
  const sheet = {cells: null, rowFormats, columnFormats: [{start: 0, end: 0, format: {locked: false}}],
    protection: {permissions: defaults, editableRanges: [{name: "Open", access: {kind: "open" as const}, ranges: grants}]}};
  expect(rowFormats).toHaveLength(100); expect(grants).toHaveLength(100);
  const limits = resolveCalculationLimits({maxCellReads: 1000, maxMaterializedCells: 1000});
  expect(checkEditableRangeProtection(sheet, range, createCalculationBudget(limits))).toBeUndefined();
  expect(checkEditableRangeProtection({...sheet, protection: {permissions: defaults}}, range, createCalculationBudget(limits)))
    .toMatchObject({status: "rejected", code: "worksheetProtected"});
});

it("clips indexed axis coverage across run edges and unions overlapping open grants", () => {
  const range = {start: {row: 3, col: 2}, end: {row: 11, col: 5}};
  const grants = [{start: {row: 5, col: 4}, end: {row: 9, col: 4}}, {start: {row: 7, col: 2}, end: {row: 8, col: 5}}];
  const sheet = {cells: null,
    rowFormats: [{start: 1, end: 4, format: {locked: false}}, {start: 7, end: 8, format: {bold: true}}, {start: 10, end: 20, format: {locked: false}}],
    columnFormats: [{start: 1, end: 3, format: {locked: false}}, {start: 5, end: 6, format: {locked: false}}],
    protection: {permissions: defaults, editableRanges: [{name: "Open", access: {kind: "open" as const}, ranges: grants}]}};
  expect(checkEditableRangeProtection(sheet, range, budget())).toBeUndefined();
  expect(checkEditableRangeProtection({...sheet, protection: {...sheet.protection, editableRanges: [
    {name: "Incomplete", access: {kind: "open"}, ranges: [grants[1]]},
  ]}}, range, budget())).toMatchObject({status: "rejected", code: "worksheetProtected"});
});
