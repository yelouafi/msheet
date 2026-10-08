import { expect, it } from "vitest";
import { createEmptyWorkbook } from "../model/create-workbook";
import { ownData, type Immutable } from "../internal/owned-data";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell, AuthoredSheet, AuthoredTable } from "../model/workbook";
import type { NamedRange } from "@msheet/core/types";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralCellPositions } from "../features/structural-cell-positions";
import { prepareStructuralFormulaOwners } from "../features/structural-formula-owners";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));

it("rewrites relocated formulas and every metadata formula using its own host worksheet", () => {
  const base = createEmptyWorkbook().document.sheets["sheet-1"];
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(1, 0, {content: {kind: "formula", formula: "=$A$2+Other!A2"}});
  const originalCells = editor.finish().cells;
  const splice = new AxisSplice("insert", base.gridRows, 1, 2);
  const relocated = prepareStructuralCellPositions(originalCells, "row", splice, budget());
  const sheets = ownData<Record<string, Immutable<AuthoredSheet>>>({
    "sheet-1": {...base, name: "Data", cells: relocated.cells, dataValidationRules: [
      {id: "v", ranges: [], condition: {kind: "customFormula", formula: "=A2>0", formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"},
    ], conditionalFormats: [{id: "cf", ranges: [], priority: 0, format: {}, condition: {type: "formula", formula: "=A2>0"}}]},
    other: {...base, id: "other", name: "Other", cells: null},
  });
  const names = ownData<Record<string, NamedRange>>({
    local: {name: "Local", sheetId: "sheet-1", scope: {kind: "worksheet", sheetId: "other"}, start: {row: 0, col: 0}, end: {row: 0, col: 0}, refersTo: "=A2+Other!A2"},
    remote: {name: "Remote", sheetId: "other", scope: {kind: "worksheet", sheetId: "sheet-1"}, start: {row: 0, col: 0}, end: {row: 0, col: 0}, refersTo: "=A2+Data!A2"},
  });
  const tables = ownData<Record<string, AuthoredTable>>({t: {id: "t", name: "T", sheetId: "other", hasHeaders: true,
    range: {start: {row: 0, col: 2}, end: {row: 2, col: 2}}, columns: [{id: "c", name: "C", index: 0,
      calculatedFormula: "=A2+Data!A2", total: {function: "none", customFormula: "=A2+Data!A2"},
      totalOverride: {kind: "formula", formula: "=A2+Data!A2"}}]}});
  const result = prepareStructuralFormulaOwners({sheets, names, tables}, "sheet-1", "row", splice, budget());
  expect(readStoredCell(result.sheets["sheet-1"].cells, 3, 0)).toMatchObject({value: {content: {formula: "=$A$4+Other!A2"}}});
  expect(result.sheets["sheet-1"].dataValidationRules?.[0].condition).toMatchObject({formula: "=A4>0"});
  expect(result.sheets["sheet-1"].conditionalFormats?.[0].condition).toMatchObject({formula: "=A4>0"});
  expect(result.names.local.refersTo).toBe("=A2+Other!A2");
  expect(result.names.remote.refersTo).toBe("=A4+Data!A4");
  expect(result.tables.t.columns[0]).toMatchObject({calculatedFormula: "=A2+Data!A4", total: {customFormula: "=A2+Data!A4"}, totalOverride: {formula: "=A2+Data!A4"}});
  expect(readStoredCell(originalCells, 1, 0)).toMatchObject({value: {content: {formula: "=$A$2+Other!A2"}}});
  expect(names.local.refersTo).toBe("=A2+Other!A2");
  expect(result.sheets.other).toBe(sheets.other);
});

it("rejects missing owners and budget exhaustion without changing source catalogs", () => {
  const base = createEmptyWorkbook().document.sheets["sheet-1"];
  const editor = new CellEditor<AuthoredCell>(null);
  for (let i = 0; i < 3; i++) editor.set(i, 0, {content: {kind: "formula", formula: "=A2"}});
  const stores = ownData({sheets: {"sheet-1": {...base, cells: editor.finish().cells}}, names: {}, tables: {}});
  const splice = new AxisSplice("insert", base.gridRows, 1, 1);
  expect(() => prepareStructuralFormulaOwners(stores, "missing", "row", splice, budget())).toThrow("Missing structural target");
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareStructuralFormulaOwners(stores, "sheet-1", "row", splice, budget(limits))).toThrow("Calculation limit");
  expect(readStoredCell(stores.sheets["sheet-1"].cells, 0, 0)).toMatchObject({value: {content: {formula: "=A2"}}});
});

it("rewrites qualified workbook names but rejects ambiguous caller-relative definitions", () => {
  const base = createEmptyWorkbook().document.sheets["sheet-1"];
  const sheets = {"sheet-1": {...base, name: "Data"}};
  const splice = new AxisSplice("insert", base.gridRows, 1, 1);
  const name: NamedRange = {name: "Rate", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 0, col: 0}, refersTo: "=Data!A2"};
  expect(prepareStructuralFormulaOwners({sheets, names: {Rate: name}, tables: {}}, "sheet-1", "row", splice, budget()).names.Rate.refersTo).toBe("=Data!A3");
  const ambiguous = {...name, refersTo: "=A2"};
  expect(() => prepareStructuralFormulaOwners({sheets, names: {Rate: ambiguous}, tables: {}}, "sheet-1", "row", splice, budget())).toThrow("caller-relative workbook name");
  expect(ambiguous.refersTo).toBe("=A2");
});
