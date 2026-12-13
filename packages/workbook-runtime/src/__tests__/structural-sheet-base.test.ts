import { expect, it } from "vitest";
import { cellKey } from "@msheet/core/cell-address";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createEmptyWorkbook } from "../model/create-workbook";
import { ownData } from "../internal/owned-data";
import { CellEditor, storedCells } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { prepareStructuralSheetBase } from "../prepare-structural-sheet-base";
import { decodeDocumentSheets } from "../decode-document-sheets";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const range = {start: {row: 2, col: 1}, end: {row: 4, col: 2}};
function fixture() {
  const base = createEmptyWorkbook({rows: 10, cols: 10}).document.sheets["sheet-1"];
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(2, 1, {content: {kind: "literal", input: "Link", value: "Link"}, hyperlink: {kind: "range", sheetId: base.id, range}});
  return ownData({...base, cells: editor.finish().cells, merges: {[cellKey(2, 1)]: range}, rowHeights: {2: 60}, hiddenRows: {3: true}, frozenRows: 3,
    borderEdges: {"h:2:1": {end: {style: {color: "#111111", width: 1, lineStyle: "solid" as const}, order: 1}}},
    filters: {f: {hiddenRows: {}, range: {start: {row: 2, col: 4}, end: {row: 5, col: 6}}, criteria: {4: {type: "blank" as const}}, hasHeaders: true, hasTotals: false}},
    rowGroups: [{id: "outline", start: 2, end: 4, collapsed: true}],
    protection: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editableRanges: [{name: "Input", ranges: [range], access: {kind: "open" as const}}]},
    printSettings: {orientation: "portrait" as const, paperSize: {kind: "preset" as const, id: "a4" as const}, margins: {kind: "preset" as const, id: "normal" as const},
      scaling: {kind: "actual" as const}, printGridlines: false, printHeadings: false, printArea: [range], repeatRows: {start: 2, end: 4}, manualRowBreaks: [2]},
  });
}

it("composes local metadata and cells into a reloadable authored sheet with exact net effects", () => {
  const source = fixture();
  const {sheet, changes} = prepareStructuralSheetBase(source, "row", "insert", 2, 2, budget());
  expect(sheet).toMatchObject({gridRows: 10, rowHeights: {4: 60}, hiddenRows: {5: true}, frozenRows: 5,
    rowGroups: [{start: 4, end: 6}], printSettings: {repeatRows: {start: 4, end: 6}, manualRowBreaks: [4]}});
  expect(sheet.merges[cellKey(4, 1)]).toEqual({start: {row: 4, col: 1}, end: {row: 6, col: 2}});
  const replay = new CellEditor<AuthoredCell>(source.cells);
  for (const change of changes) {
    if (change.after.present) replay.set(change.row, change.col, change.after.value); else replay.delete(change.row, change.col);
  }
  expect([...storedCells(replay.finish().cells)]).toEqual([...storedCells(sheet.cells)]);
  expect(new Set(changes.map(change => cellKey(change.row, change.col))).size).toBe(changes.length);
  const encoded = {...sheet, cells: [...storedCells(sheet.cells)].map(([row, col, data]) => ({row, col, data}))};
  expect(decodeDocumentSheets({[sheet.id]: encoded}, [sheet.id], null, budget()).sheets[sheet.id]).toEqual(sheet);
  expect(source.gridRows).toBe(10);
});

it("round-trips insertion/deletion across both axes and keeps retained versions unchanged", () => {
  const source = fixture();
  for (const axis of ["row", "col"] as const) {
    const inserted = prepareStructuralSheetBase(source, axis, "insert", 2, 2, budget());
    const restored = prepareStructuralSheetBase(inserted.sheet, axis, "delete", 2, 2, budget());
    expect(restored.sheet).toEqual(source);
    expect(inserted.sheet[axis === "row" ? "gridRows" : "gridCols"]).toBe(10);
  }
});

it("leaves the source intact when later participant preparation exhausts its budget", () => {
  const source = fixture(), cells = source.cells;
  expect(() => prepareStructuralSheetBase(source, "row", "insert", 2, 2, budget({maxCellReads: 5}))).toThrow("Calculation limit");
  expect(source.cells).toBe(cells);
  expect(source.rowGroups[0].start).toBe(2);
  expect(() => prepareStructuralSheetBase(source, "row", "delete", 10, 1, budget())).toThrow("axis splice");
});
