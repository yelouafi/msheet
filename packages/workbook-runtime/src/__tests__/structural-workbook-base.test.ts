import { expect, it } from "vitest";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { createEmptyWorkbook } from "../model/create-workbook";
import { ownData } from "../internal/owned-data";
import { CellEditor, storedCells, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { prepareStructuralWorkbookBase } from "../prepare-structural-workbook-base";
import { decodeDocumentAuthored } from "../decode-document-authored";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const range = {start: {row: 2, col: 1}, end: {row: 4, col: 1}}, nameKey = getNamedRangeStorageKey("Rate");
function fixture() {
  const document = createEmptyWorkbook({rows: 10, cols: 10}).document, base = document.sheets["sheet-1"];
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(2, 0, {content: {kind: "literal", input: "Go", value: "Go"}, hyperlink: {kind: "range", sheetId: base.id, range}});
  editor.set(3, 3, {content: {kind: "formula", formula: "=Sheet1!$B$3"}});
  const cells = editor.finish().cells;
  const header = {name: "Chart", sheetId: "other", zIndex: 0, anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100}};
  return ownData({...document, sheets: {"sheet-1": {...base, cells}, other: {...base, id: "other", name: "Other", cells,
    dataValidationRules: [{id: "rule", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: true, invalidBehavior: "reject" as const,
      condition: {kind: "list" as const, source: {kind: "reference" as const, formula: "=Sheet1!$B$3:$B$5"}, formulaAnchor: {row: 0, col: 0}}}]}}, sheetOrder: ["sheet-1", "other"],
    namedRanges: {[nameKey]: {name: "Rate", sheetId: base.id, ...range}}, sheetObjects: {
      chart: {...header, id: "chart", kind: "chart" as const, chart: {source: {kind: "range" as const, sheetId: base.id, range, orientation: "columns" as const}}},
      named: {...header, id: "named", kind: "chart" as const, chart: {source: {kind: "namedRange" as const, name: "Rate", orientation: "columns" as const}}},
    }});
}
function encoded(document: ReturnType<typeof fixture> | ReturnType<typeof prepareStructuralWorkbookBase>["document"]) {
  return {...document, sheets: Object.fromEntries(Object.entries(document.sheets).map(([id, sheet]) => [id, {...sheet,
    cells: [...storedCells(sheet.cells)].map(([row, col, data]) => ({row, col, data}))}]))};
}

it("composes local movement and cross-sheet references exactly once into reloadable authored data", () => {
  const source = fixture();
  const result = prepareStructuralWorkbookBase(source, "sheet-1", "row", "insert", 2, 2, budget());
  expect(readStoredCell(result.document.sheets["sheet-1"].cells, 4, 0)).toMatchObject({value: {hyperlink: {range: {start: {row: 4}, end: {row: 6}}}}});
  expect(readStoredCell(result.document.sheets.other.cells, 2, 0)).toMatchObject({value: {hyperlink: {range: {start: {row: 4}, end: {row: 6}}}}});
  expect(result.document.sheets.other.dataValidationRules?.[0].condition).toMatchObject({source: {kind: "reference", formula: "=Sheet1!$B$5:$B$7"}});
  expect(result.document.namedRanges[nameKey].start.row).toBe(4);
  expect(readStoredCell(result.document.sheets["sheet-1"].cells, 5, 3)).toMatchObject({value: {content: {formula: "=Sheet1!$B$5"}}});
  expect(readStoredCell(result.document.sheets.other.cells, 3, 3)).toMatchObject({value: {content: {formula: "=Sheet1!$B$5"}}});
  for (const [id, changes] of Object.entries(result.changes)) {
    const replay = new CellEditor<AuthoredCell>(source.sheets[id as keyof typeof source.sheets].cells);
    for (const change of changes) {
      if (change.after.present) replay.set(change.row, change.col, change.after.value); else replay.delete(change.row, change.col);
    }
    expect([...storedCells(replay.finish().cells)]).toEqual([...storedCells(result.document.sheets[id].cells)]);
  }
  expect(result.document.sheetObjects.chart).toMatchObject({chart: {source: {range: {start: {row: 4}, end: {row: 6}}}}});
  expect(Object.keys(result.changes).sort()).toEqual(["other", "sheet-1"]);
  expect(encoded(decodeDocumentAuthored(encoded(result.document), budget()).document)).toEqual(encoded(result.document));
  expect(encoded(prepareStructuralWorkbookBase(result.document, "sheet-1", "row", "delete", 2, 2, budget()).document)).toEqual(encoded(source));
});

it("keeps deleted-name and validation-source errors coherent with detached charts and links", () => {
  const source = fixture();
  const result = prepareStructuralWorkbookBase(source, "sheet-1", "row", "delete", 2, 3, budget());
  expect(result.document.namedRanges[nameKey].referenceError).toBe("#REF!");
  expect(readStoredCell(result.document.sheets.other.cells, 3, 3)).toMatchObject({value: {content: {formula: "=#REF!"}}});
  expect(result.document.sheets.other.dataValidationRules?.[0].condition).toMatchObject({source: {kind: "reference", formula: "=#REF!"}});
  for (const id of ["chart", "named"]) {
    const object = result.document.sheetObjects[id];
    expect(object.kind === "chart" ? object.chart?.source : null).toBeUndefined();
  }
  expect(encoded(decodeDocumentAuthored(encoded(result.document), budget()).document)).toEqual(encoded(result.document));
  expect(source.namedRanges[nameKey].start.row).toBe(2);
});

it("preserves a mixed-sheet formula range while preparing the structural edit", () => {
  const original = fixture(), editor = new CellEditor<AuthoredCell>(original.sheets.other.cells);
  editor.set(1, 1, {content: {kind: "formula", formula: "=SUM(Sheet1!B3:Other!B5)"}});
  const source = ownData({...original, sheets: {...original.sheets, other: {...original.sheets.other, cells: editor.finish().cells}}});
  const result = prepareStructuralWorkbookBase(source, "sheet-1", "row", "insert", 2, 2, budget());
  expect(result.document.sheets["sheet-1"].gridRows).toBe(10);
  expect(readStoredCell(result.document.sheets.other.cells, 1, 1)).toMatchObject({value: {content: {formula: "=SUM(Sheet1!B3:Other!B5)"}}});
  expect(source.sheets["sheet-1"].gridRows).toBe(10);
});

it("discards cross-owner budget failures without modifying original workbook state", () => {
  const source = fixture(), before = encoded(source);
  expect(() => prepareStructuralWorkbookBase(source, "sheet-1", "row", "insert", 2, 2, budget({maxCellReads: 8}))).toThrow("Calculation limit");
  expect(encoded(source)).toEqual(before);
});
