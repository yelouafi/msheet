import { expect, it } from "vitest";
import { normalizePivotDefinition } from "@msheet/pivot";
import { validateDocumentPivotPlacements } from "../features/document-pivot-placements";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { CellEditor } from "../internal/cell-store";
import { storeDomainData } from "../model/domain-data";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentSheets } from "../decode-document-sheets";
import { decodeDocumentPivotSources } from "../features/document-pivot-sources";
import { decodeDocumentPivots } from "../features/document-pivots";
import { decodeDocumentPivotCalculations } from "../features/document-pivot-calculations";
import { prepareDocumentCalculatedCells } from "../features/document-calculated-cells";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const region = {start: {row: 3, col: 3}, end: {row: 4, col: 4}};
function fixture(): Parameters<typeof validateDocumentPivotPlacements>[0] {
  const definition = storeDomainData(normalizePivotDefinition({rowFieldIds: [], columnFieldIds: [], filters: [], measures: []}));
  return {owners: {p: {id: "p", name: "Report", sourceId: "s", sheetId: "report", anchor: {row: 2, col: 2}, definition}},
    calculations: {p: {layout: {width: 3, height: 4, headerRowCount: 0, rowHeaderColumnCount: 0, cells: []}}},
    sources: {s: {id: "s", kind: "range", revision: 1, refreshPolicy: "manual", sheetId: "data", range: region, fieldIds: ["a", "b"]}},
    sheets: {report: {gridRows: 10, gridCols: 10, cells: null, merges: {}}}, calculatedCells: {}, tables: {}};
}
const validate = (input: Parameters<typeof validateDocumentPivotPlacements>[0]) => validateDocumentPivotPlacements(input, budget());

it("composes exported sheets, owners and calculated payloads before placement", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), shared = budget();
  const {sheets} = decodeDocumentSheets(saved.sheets, saved.sheetOrder, saved.settings.workbookName, shared);
  const sources = decodeDocumentPivotSources(saved.pivotSources, sheets, {}, shared);
  const owners = decodeDocumentPivots(saved.pivotTables, sheets, sources, shared);
  const calculations = decodeDocumentPivotCalculations(saved.results.pivots, owners, sources, saved.settings.locale, shared);
  const sheet = sheets["sheet-1"], calculatedCells = {"sheet-1": prepareDocumentCalculatedCells(saved.results.cells["sheet-1"],
    {rows: sheet.gridRows, cols: sheet.gridCols}, resolveCalculationLimits(), shared)};
  const input = {owners, calculations, sources, sheets, calculatedCells, tables: {}};
  expect(validateDocumentPivotPlacements(input, shared)).toMatchObject([{id: "pivot-1", sheetId: "sheet-1", range: {start: {row: 0, col: 4}}}]);
  expect(() => validate({...input, owners: {"pivot-1": {...owners["pivot-1"], anchor: {row: 0, col: 0}}}})).toThrow("overlaps source");
});

it("derives owned regions and validates simultaneous final sibling placements", () => {
  const input = fixture(), owner = input.owners.p;
  const pair = {...input, owners: {...input.owners, q: {...owner, id: "q", anchor: {row: 6, col: 2}}},
    calculations: {...input.calculations, q: input.calculations.p}};
  const regions = validate(pair);
  expect(regions).toHaveLength(2); expect(Object.isFrozen(regions[0].range)).toBe(true);
  expect(validate({...pair, owners: {p: {...owner, anchor: {row: 6, col: 2}}, q: {...pair.owners.q, anchor: owner.anchor}}})).toHaveLength(2);
  expect(() => validate({...pair, owners: {...pair.owners, q: {...pair.owners.q, anchor: {row: 5, col: 2}}}})).toThrow("overlaps pivot");
});

it("rejects incomplete geometry without growing the saved grid", () => {
  const input = fixture();
  const patches: Partial<Parameters<typeof validateDocumentPivotPlacements>[0]>[] = [{sheets: {}}, {calculations: {}}, {sources: {}},
    {sheets: {report: {...input.sheets.report, gridRows: 5}}},
    {owners: {p: {...input.owners.p, anchor: {row: 10, col: 0}}}},
    {calculations: {p: {layout: {...input.calculations.p.layout, width: Number.MAX_SAFE_INTEGER}}}}];
  for (const patch of patches) {
    expect(() => validate({...input, ...patch})).toThrow(TypeError);
  }
  expect(input.sheets.report.gridRows).toBe(10);
  expect(validate({...input, calculations: {p: {layout: {...input.calculations.p.layout, width: 0, height: 20}}}})).toEqual([]);
});

it("uses current source, merge and table collision rules", () => {
  const input = fixture(), source = input.sources.s;
  if (source.kind !== "range") throw new Error("Expected range.");
  expect(() => validate({...input, sources: {s: {...source, sheetId: "report"}}})).toThrow("overlaps source");
  expect(() => validate({...input, sheets: {report: {...input.sheets.report, merges: {m: region}}}})).toThrow("overlaps merge");
  expect(() => validate({...input, tables: {t: {id: "t", sheetId: "report", range: region}}})).toThrow("overlaps table");
  expect(() => validate({...input, sources: {s: {id: "s", kind: "table", revision: 1, refreshPolicy: "manual", tableId: "missing"}}})).toThrow("source table");
  expect(validate({...input, tables: {t: {id: "t", sheetId: "elsewhere", range: region}}})).toHaveLength(1);
});

it("preserves formatted blanks while rejecting authored content and crossing spills", () => {
  const input = fixture(), cells = new CellEditor<AuthoredCell>(null);
  cells.set(3, 3, {content: {kind: "literal", input: "", value: null}, format: {displayFormat: "0.00"}});
  expect(validate({...input, sheets: {report: {...input.sheets.report, cells: cells.finish().cells}}})).toHaveLength(1);
  const formula = new CellEditor<AuthoredCell>(null);
  formula.set(3, 3, {content: {kind: "formula", formula: '=IF(FALSE,1,"")'}});
  expect(() => validate({...input, sheets: {report: {...input.sheets.report, cells: formula.finish().cells}}})).toThrow("overlaps cell");
  const spill = new CellEditor<CalculatedCell>(null);
  spill.set(0, 3, {value: null, spill: {kind: "anchor", width: 1, height: 4}});
  expect(() => validate({...input, calculatedCells: {report: spill.finish().cells}})).toThrow("overlaps spill");
});

it("bounds collision scans under one budget, including sparse cell traversal", () => {
  const input = fixture(), cells = new CellEditor<AuthoredCell>(null);
  for (let col = 0; col < 3; col++) cells.set(9, col, {content: {kind: "literal", input: "", value: null}});
  const populated = {...input, sheets: {report: {...input.sheets.report, cells: cells.finish().cells}}};
  expect(() => validateDocumentPivotPlacements(populated, budget({maxCellReads: 2}))).toThrow("Calculation limit");
  expect(() => validateDocumentPivotPlacements(input, budget({maxMaterializedCells: 1, maxCellReads: 1}))).not.toThrow();
  expect(validate(populated)).toHaveLength(1);
});
