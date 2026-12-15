import { expect, it } from "vitest";
import { prepareFormulaRewrite, prepareSheetReferenceRename } from "../features/sheet-references";
import { renameTableColumnsRefsInFormula } from "@msheet/formula-language";
import { createEmptyWorkbook } from "../model/create-workbook";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredSheet } from "../model/workbook";
import type {NamedRange} from "@msheet/core/types";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";

it("rewrites every existing formula-bearing metadata family without mutating retained inputs", () => {
  const initial = createEmptyWorkbook();
  const sheet = ownData<Immutable<AuthoredSheet>>({ ...initial.document.sheets["sheet-1"], dataValidationRules: [
    { id: "number", ranges: [], condition: { kind: "number", mode: "decimal", operator: "between",
      operand: { kind: "formula", formula: "=Data!A1" }, operand2: { kind: "formula", formula: "=Data!A2" } },
      allowBlank: true, invalidBehavior: "reject" },
    { id: "custom", ranges: [], condition: { kind: "customFormula", formula: "=Data!A1>0", formulaAnchor: { row: 0, col: 0 } },
      allowBlank: true, invalidBehavior: "reject" },
  ], conditionalFormats: [
    { id: "scale", ranges: [], priority: 0, format: {}, condition: { type: "colorScale", minColor: "#000000", maxColor: "#FFFFFF",
      min: { type: "formula", value: { kind: "formula", formula: "=Data!A1" } } } },
    { id: "formula", ranges: [], priority: 1, format: {}, condition: { type: "formula", formula: "=Data!A1>0" } },
  ] });
  const names = ownData<Record<string, NamedRange>>({ Rate: { name: "Rate", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 0, col: 0}, refersTo: "=Data!A1" } });
  const tables = ownData<Record<string, SpreadsheetTable>>({ t: { id: "t", name: "T", sheetId: "sheet-1", hasHeaders: true,
    range: { start: {row: 0, col: 0}, end: {row: 2, col: 0} },
    columns: [{ id: "c", name: "Data!A1", index: 0, calculatedFormula: "=Data!A1", total: { function: "none", customFormula: "=Data!A2" } }],
  } });
  const result = prepareSheetReferenceRename({ oldName: "Data", newName: "New Data", sheets: { "sheet-1": sheet },
    programs: {}, names, tables });
  expect(JSON.stringify(result.sheets["sheet-1"].dataValidationRules)).not.toContain('=Data!');
  expect(JSON.stringify(result.sheets["sheet-1"].conditionalFormats)).not.toContain('=Data!');
  expect(result.names.Rate.refersTo).toBe("='New Data'!A1");
  expect(result.tables.t.columns[0]).toMatchObject({ name: "Data!A1", calculatedFormula: "='New Data'!A1", total: { customFormula: "='New Data'!A2" } });
  expect(names.Rate.refersTo).toBe("=Data!A1");
  expect(tables.t.columns[0].calculatedFormula).toBe("=Data!A1");
  expect(sheet.dataValidationRules?.[0].condition).toMatchObject({ operand: { formula: "=Data!A1" } });
});

it("uses validation formula anchors and stored table ownership for implicit column rewrites", () => {
  const initial = createEmptyWorkbook();
  const sheets = ownData({...initial.document.sheets, "sheet-1": {...initial.document.sheets["sheet-1"], dataValidationRules: [
    {id: "inside", ranges: [{start: {row: 10, col: 0}, end: {row: 10, col: 0}}], condition: {kind: "number" as const, mode: "decimal" as const, operator: "greaterThan" as const,
      formulaAnchor: {row: 1, col: 0}, operand: {kind: "formula" as const, formula: "=[@Amount]"}}, allowBlank: true, invalidBehavior: "reject" as const},
    {id: "outside", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], condition: {kind: "customFormula" as const, formulaAnchor: {row: 10, col: 0}, formula: "=[@Amount]"}, allowBlank: true, invalidBehavior: "reject" as const},
  ]}});
  const table: SpreadsheetTable = {id: "table", name: "Sales", sheetId: "sheet-1", hasHeaders: true,
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, columns: [{id: "column", name: "Amount", index: 0, calculatedFormula: "=[@Amount]", total: {function: "none", customFormula: "=SUM([Amount])"}}]};
  const result = prepareFormulaRewrite({sheets, tables: ownData({table}), programs: {}, names: {},
    rewrite: (formula, owner) => renameTableColumnsRefsInFormula(formula, {tableName: "Sales", renames: [{oldColumnName: "Amount", newColumnName: "Revenue"}],
      includeImplicit: owner.tableId === "table" || owner.cell?.row === 1})});
  expect(result.sheets["sheet-1"].dataValidationRules?.[0].condition).toMatchObject({operand: {formula: "=[@Revenue]"}});
  expect(result.sheets["sheet-1"].dataValidationRules?.[1].condition).toMatchObject({formula: "=[@Amount]"});
  expect(result.tables.table.columns[0]).toMatchObject({calculatedFormula: "=[@Revenue]", total: {customFormula: "=SUM([Revenue])"}});
});
