import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { cellKey } from "@msheet/core/cell-address";
import { createEmptyWorkbook } from "../model/create-workbook";
import { ownData } from "../internal/owned-data";
import { CellShift } from "../internal/cell-shift";
import { CellEditor, storedCells, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { prepareCellShiftSheetBase } from "../prepare-cell-shift-sheet-base";
import { decodeDocumentSheets } from "../decode-document-sheets";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const range = {start: {row: 2, col: 1}, end: {row: 4, col: 2}};
const edge = ownData({style: {color: "#111111", width: 1, lineStyle: "solid" as const}, order: 3});
function fixture() {
  const base = createEmptyWorkbook({rows: 10, cols: 10}).document.sheets["sheet-1"];
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(2, 1, {content: {kind: "literal", input: "anchor", value: "anchor"}});
  return ownData({...base, cells: editor.finish().cells, merges: {[cellKey(2, 1)]: range},
    rowHeights: {2: 60}, hiddenRows: {3: true}, frozenRows: 3,
    borderEdges: {"h:2:1": {start: edge, end: edge}, "v:1:2": {start: edge, end: edge}},
    filters: {f: {hiddenRows: {}, range: {start: {row: 5, col: 1}, end: {row: 7, col: 2}}, criteria: {1: {type: "blank" as const}},
      hasHeaders: true, hasTotals: true, sort: {kind: "value" as const, col: 1, order: "asc" as const}}},
    rowGroups: [{id: "outline", start: 2, end: 4, collapsed: true}],
    protection: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
      editableRanges: [{name: "Input", ranges: [range], access: {kind: "open" as const}}]},
    printSettings: {orientation: "portrait" as const, paperSize: {kind: "preset" as const, id: "a4" as const},
      margins: {kind: "preset" as const, id: "normal" as const}, scaling: {kind: "actual" as const},
      printGridlines: false, printHeadings: false, printArea: [range], repeatRows: {start: 2, end: 4}, manualRowBreaks: [2]},
  });
}

it("moves local geometry and authored cells while preserving dimensions and whole-axis metadata", () => {
  const source = fixture();
  const {sheet, changes} = prepareCellShiftSheetBase(source, new CellShift("insert", "row", 10, 2, 2, 1, 2), budget());
  expect(sheet.gridRows).toBe(10); expect(sheet.gridCols).toBe(10);
  for (const key of ["rowHeights", "hiddenRows", "frozenRows", "rowGroups"] as const) expect(sheet[key]).toBe(source[key]);
  expect(sheet.merges[cellKey(4, 1)]).toEqual({start: {row: 4, col: 1}, end: {row: 6, col: 2}});
  expect(sheet.filters?.f.range).toEqual({start: {row: 7, col: 1}, end: {row: 9, col: 2}});
  expect(sheet.borderEdges).toEqual({"h:2:1": {start: edge}, "h:4:1": {end: edge},
    "v:1:2": {start: edge}, "v:1:4": {end: edge}});
  expect(sheet.printSettings?.printArea).toEqual([sheet.merges[cellKey(4, 1)]]);
  expect(sheet.printSettings?.repeatRows).toBe(source.printSettings.repeatRows);
  expect(sheet.printSettings?.manualRowBreaks).toBe(source.printSettings.manualRowBreaks);
  expect(sheet.protection?.editableRanges?.[0].ranges).toEqual([sheet.merges[cellKey(4, 1)]]);
  expect(sheet.protection?.permissions).toBe(source.protection.permissions);
  const replay = new CellEditor<AuthoredCell>(source.cells);
  for (const change of changes) {
    if (change.after.present) replay.set(change.row, change.col, change.after.value); else replay.delete(change.row, change.col);
  }
  expect([...storedCells(replay.finish().cells)]).toEqual([...storedCells(sheet.cells)]);
  const encoded = {...sheet, cells: [...storedCells(sheet.cells)].map(([row, col, data]) => ({row, col, data}))};
  expect(decodeDocumentSheets({[sheet.id]: encoded}, [sheet.id], null, budget()).sheets[sheet.id]).toEqual(sheet);
  expect(prepareCellShiftSheetBase(sheet, new CellShift("delete", "row", 10, 2, 2, 1, 2), budget()).sheet).toEqual(source);
});

it("rejects partial merges and filters, and detects insertion overflow in border-only and structured owners", () => {
  const source = fixture();
  for (const index of [2, 5]) expect(() => prepareCellShiftSheetBase(source,
    new CellShift("delete", "row", 10, index, 1, 1, 1), budget())).toThrow("split");
  expect(() => prepareCellShiftSheetBase(source, new CellShift("insert", "row", 10, 2, 3, 1, 2), budget())).toThrow("discard");
  const borderOnly = ownData({...source, merges: {}, filters: {}, cells: null, borderEdges: {"h:10:1": {start: edge}}});
  expect(() => prepareCellShiftSheetBase(borderOnly, new CellShift("insert", "row", 10, 2, 1, 1, 1), budget())).toThrow("border owner");
  expect(readStoredCell(source.cells, 2, 1).present).toBe(true);
  expect(source.filters.f.range.end.row).toBe(7);
});

it("removes deleted anchors and roles without promoting body rows to headers or totals", () => {
  const source = fixture();
  const removed = prepareCellShiftSheetBase(source, new CellShift("delete", "row", 10, 2, 1, 1, 2), budget()).sheet;
  expect(readStoredCell(removed.cells, 2, 1).present).toBe(false);
  expect(removed.merges[cellKey(2, 1)]).toEqual({start: {row: 2, col: 1}, end: {row: 3, col: 2}});
  expect(prepareCellShiftSheetBase(source, new CellShift("delete", "row", 10, 5, 1, 1, 2), budget()).sheet.filters?.f.hasHeaders).toBe(false);
  expect(prepareCellShiftSheetBase(source, new CellShift("delete", "row", 10, 7, 1, 1, 2), budget()).sheet.filters?.f.hasTotals).toBe(false);
  const all = prepareCellShiftSheetBase(source, new CellShift("delete", "row", 10, 0, 10, 1, 2), budget()).sheet;
  expect(all.merges).toEqual({}); expect(all.filters).toEqual({});
  expect(all.protection?.editableRanges).toEqual([]); expect(all.printSettings?.printArea).toEqual([]);
  expect(all.protection?.permissions).toBe(source.protection.permissions);
});

it("moves and retires filter criteria and sort columns only for filters inside the affected lane", () => {
  const source = ownData({...fixture(), merges: {}, borderEdges: {}});
  const shifted = prepareCellShiftSheetBase(source, new CellShift("insert", "col", 10, 1, 2, 5, 7), budget()).sheet;
  expect(shifted.filters?.f).toMatchObject({range: {start: {row: 5, col: 3}, end: {row: 7, col: 4}},
    criteria: {3: {type: "blank"}}, sort: {col: 3}});
  const removed = prepareCellShiftSheetBase(source, new CellShift("delete", "col", 10, 1, 1, 5, 7), budget()).sheet;
  expect(removed.filters?.f.criteria).toEqual({}); expect(removed.filters?.f.sort).toBeUndefined();
  expect(prepareCellShiftSheetBase(source, new CellShift("insert", "col", 10, 1, 2, 0, 1), budget()).sheet.filters).toBe(source.filters);
});

it("keeps no-op identity and rejects invalid bounds and resource exhaustion without changing the source", () => {
  const source = fixture();
  expect(prepareCellShiftSheetBase(source, new CellShift("delete", "row", 10, 0, 1, 8, 9), budget()).sheet).toBe(source);
  expect(() => prepareCellShiftSheetBase(source, new CellShift("delete", "row", 10, 0, 1, 8, 10), budget())).toThrow("fit");
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareCellShiftSheetBase(source, new CellShift("insert", "row", 10, 2, 2, 1, 2), budget(limits))).toThrow("Calculation limit");
  expect(source.merges[cellKey(2, 1)]).toEqual(range);
});

it("preserves empty-criteria snapshot exclusions when a complete filter moves with its lane", () => {
  const original = fixture();
  const source = ownData({...original, filters: {f: {...original.filters.f, criteria: {}, hiddenRows: {6: true as const}}}});
  const next = prepareCellShiftSheetBase(source, new CellShift("insert", "row", 10, 6, 1, 1, 2), budget()).sheet;
  expect(next.filters).toEqual({f: {...source.filters.f, range: {start: {row: 5, col: 1}, end: {row: 8, col: 2}}, hiddenRows: {7: true}}});
  expect(next.hiddenRows).toEqual({3: true});
});
