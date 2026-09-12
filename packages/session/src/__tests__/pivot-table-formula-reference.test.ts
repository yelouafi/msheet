import { coordToLabel } from "@msheet/core/cell-address";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { CellCoord, CellValue } from "@msheet/core/types";
import {
  createPivotRangeSource,
  type PivotTabularCellRole,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
} from "@msheet/workbook";
import {
  type PivotDefinition,
} from "@msheet/core/pivot-definition";
import { describe, expect, it } from "vitest";
import { SpreadsheetSession } from "../SpreadsheetSession";

interface PivotFormulaFixture {
  engine: SpreadsheetEngine;
  pivotTableId: string;
  session: SpreadsheetSession;
  sheetId: string;
}

function createPivotFormulaFixture(
  options: ConstructorParameters<typeof SpreadsheetEngine>[0] = {},
): PivotFormulaFixture {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 30,
    cols: 12,
    ...options,
  });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  [
    ["Region", "Product", "Sales"],
    ["North", "Apples", "10"],
    ["North", "Pears", "20"],
    ["South", "Apples", "5"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(sheetId, row, col, value));
  });

  const sourceId = "formula-pivot-source";
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: {
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    },
  }));
  const definition: PivotDefinition = {
    rowFieldIds: [`${sourceId}:field:1`],
    columnFieldIds: [`${sourceId}:field:2`],
    filters: [],
    measures: [{
      id: "sales-sum",
      sourceFieldId: `${sourceId}:field:3`,
      caption: "Sum of Sales",
      summarizeBy: "sum",
    }],
  };
  const created = engine.createPivotTable({
    sourceId,
    sheetId,
    anchor: { row: 8, col: 0 },
    definition,
  });
  if (!created.ok) throw new Error("Expected PivotTable creation to succeed");
  return {
    engine,
    pivotTableId: created.pivotTable.id,
    session,
    sheetId,
  };
}

function findPivotCell(
  fixture: PivotFormulaFixture,
  role: PivotTabularCellRole,
  rowItem?: CellValue,
  columnItem?: CellValue,
): CellCoord {
  const result = fixture.engine.getPivotTableResultState(fixture.pivotTableId);
  const cell = result?.layout?.cells.find((candidate) => (
    candidate.role === role
    && (rowItem === undefined
      || candidate.coordinates?.row.some((member) => member.displayValue === rowItem))
    && (columnItem === undefined
      || candidate.coordinates?.column.some((member) => member.displayValue === columnItem))
  ));
  const anchor = result?.region?.anchor;
  if (!cell || !anchor) throw new Error(`Expected PivotTable ${role} cell`);
  return {
    row: anchor.row + cell.offset.row,
    col: anchor.col + cell.offset.col,
  };
}

function unwrapValue(value: CellValue): string | number | boolean | null | object {
  return isNumericValue(value) ? numericToApproxNumber(value) : value;
}

describe("PivotTable formula reference generation", () => {
  it("inserts and evaluates semantic references for detail values and grand totals", () => {
    const fixture = createPivotFormulaFixture();
    const detail = findPivotCell(fixture, "value", "North", "Apples");
    fixture.session.selection.setActiveCell({ row: 0, col: 5 });
    fixture.session.editor.startEditing("=");

    fixture.session.editor.insertFormulaRef(detail);

    expect(fixture.session.getState().editValue).toBe(
      '=GETPIVOTDATA("Sum of Sales",$A$9,"Region","North","Product","Apples")',
    );
    fixture.session.editor.finishFormulaRef();
    fixture.session.editor.commitEdit();
    expect(unwrapValue(
      fixture.engine.getCellData(fixture.sheetId, 0, 5)?.value ?? null,
    )).toBe(10);

    const grandTotal = findPivotCell(fixture, "grandTotal");
    fixture.session.selection.setActiveCell({ row: 1, col: 5 });
    fixture.session.editor.startEditing("=");
    fixture.session.editor.insertFormulaRef(grandTotal);

    expect(fixture.session.getState().editValue).toBe(
      '=GETPIVOTDATA("Sum of Sales",$A$9)',
    );
    fixture.session.editor.finishFormulaRef();
    fixture.session.editor.commitEdit();
    expect(unwrapValue(
      fixture.engine.getCellData(fixture.sheetId, 1, 5)?.value ?? null,
    )).toBe(35);
  });

  it("localizes generated references and qualifies cross-sheet anchors", () => {
    const fixture = createPivotFormulaFixture({
      locale: "fr-FR",
      decimalSeparator: ",",
      functionLanguage: "fr",
    });
    fixture.session.sheets.renameSheet(fixture.sheetId, "Pivot Data");
    fixture.session.sheets.addSheet();
    const formulaSheetId = fixture.session.getState().activeSheetId;
    fixture.session.sheets.renameSheet(formulaSheetId, "Analysis");
    fixture.session.selection.setActiveCell({ row: 0, col: 0 });
    fixture.session.editor.startEditing("=");

    fixture.session.sheets.setActiveSheet(fixture.sheetId);
    fixture.session.editor.insertFormulaRef(
      findPivotCell(fixture, "value", "North", "Apples"),
    );

    expect(fixture.session.getState().editValue).toBe(
      '=LIREDONNEESTABCROISDYNAMIQUE("Sum of Sales";\'Pivot Data\'!$A$9;"Region";"North";"Product";"Apples")',
    );
    fixture.session.editor.finishFormulaRef();
    fixture.session.sheets.setActiveSheet(formulaSheetId);
    fixture.session.editor.commitEdit();
    expect(fixture.engine.getCellData(formulaSheetId, 0, 0)?.input).toBe(
      '=GETPIVOTDATA("Sum of Sales",\'Pivot Data\'!$A$9,"Region","North","Product","Apples")',
    );
    expect(unwrapValue(
      fixture.engine.getCellData(formulaSheetId, 0, 0)?.value ?? null,
    )).toBe(10);
  });

  it("falls back to an ordinary reference for PivotTable headers", () => {
    const fixture = createPivotFormulaFixture();
    const rowHeader = findPivotCell(fixture, "rowFieldHeader");
    fixture.session.selection.setActiveCell({ row: 0, col: 5 });
    fixture.session.editor.startEditing("=");

    fixture.session.editor.insertFormulaRef(rowHeader);

    expect(fixture.session.getState().editValue).toBe(`=${coordToLabel(rowHeader)}`);
  });

  it("falls back when the workbook does not register GETPIVOTDATA", () => {
    const fixture = createPivotFormulaFixture({
      includeDefaultFormulaFunctionPacks: false,
    });
    const detail = findPivotCell(fixture, "value", "North", "Apples");
    fixture.session.selection.setActiveCell({ row: 0, col: 5 });
    fixture.session.editor.startEditing("=");

    fixture.session.editor.insertFormulaRef(detail);

    expect(fixture.session.getState().editValue).toBe(`=${coordToLabel(detail)}`);
  });

  it("replaces a generated semantic reference with a normal range when dragging", () => {
    const fixture = createPivotFormulaFixture();
    const detail = findPivotCell(fixture, "value", "North", "Apples");
    fixture.session.selection.setActiveCell({ row: 0, col: 5 });
    fixture.session.editor.startEditing("=");
    fixture.session.editor.insertFormulaRef(detail);

    const end = {
      row: detail.row,
      col: detail.col + 1,
    };
    fixture.session.editor.extendFormulaRef(end);

    expect(fixture.session.getState().editValue).toBe(
      `=${coordToLabel(detail)}:${coordToLabel(end)}`,
    );
  });
});
