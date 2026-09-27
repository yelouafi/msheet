import {coordToLabel} from "@msheet/core/cell-address";
import type {CellCoord, CellValue} from "@msheet/core/types";
import type {PivotTabularCellRole} from "@msheet/pivot";
import {FORMULA_FUNCTION_PACK as references} from "@msheet/formula-pack-reference";
import {afterEach, describe, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, type WorkbookSession} from "../runtime";
interface PivotFormulaFixture {session: WorkbookSession; sheetId: string; pivotTableId: string}
const sessions: WorkbookSession[] = [];
afterEach(() => sessions.splice(0).forEach(session => session.dispose()));
async function createPivotFormulaFixture(options: {localized?: boolean; withoutReferences?: boolean} = {}): Promise<PivotFormulaFixture> {
  const session = createWorkbookSession({rows: 30, cols: 12, formulaFunctionPacks: options.withoutReferences ? [] : [references]}, error => {throw error;});
  sessions.push(session);
  const sheetId = "sheet-1";
  if (options.localized) expect(await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", functionLanguage: "fr"}})).toMatchObject({status: "committed"});
  expect(await session.pasteText("Region\tProduct\tSales\nNorth\tApples\t10\nNorth\tPears\t20\nSouth\tApples\t5")).toMatchObject({status: "committed"});
  expect(await session.execute({kind: "pivot.create", name: "Sales report", sheetId, anchor: {row: 8, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "product", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: ["product"], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]},
  })).toMatchObject({status: "committed"});
  return {session, sheetId, pivotTableId: "pivot-1"};
}
async function commit(fixture: PivotFormulaFixture, cell: CellCoord, value: number) {
  const session = fixture.session, before = session.snapshot();
  session.finishFormulaReference();
  expect(await session.commitEdit()).toMatchObject({status: "committed"});
  const after = session.snapshot();
  expect(after.workbook.cell(before.editing!.sheetId, cell)?.value).toEqual({kind: "number", value});
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
}
function findPivotCell(
  fixture: PivotFormulaFixture,
  role: PivotTabularCellRole,
  rowItem?: CellValue,
  columnItem?: CellValue,
): CellCoord {
  const document = fixture.session.snapshot().workbook.document();
  const result = document.results.pivots[fixture.pivotTableId];
  const cell = result?.layout?.cells.find((candidate) => (
    candidate.role === role
    && (rowItem === undefined
      || candidate.coordinates?.row.some((member) => member.displayValue === rowItem))
    && (columnItem === undefined
      || candidate.coordinates?.column.some((member) => member.displayValue === columnItem))
  ));
  const anchor = document.pivotTables[fixture.pivotTableId].anchor;
  if (!cell || !anchor) throw new Error(`Expected PivotTable ${role} cell`);
  return {
    row: anchor.row + cell.offset.row,
    col: anchor.col + cell.offset.col,
  };
}

describe("PivotTable formula reference generation", async () => {
  it("inserts and evaluates semantic references for detail values and grand totals", async () => {
    const fixture = await createPivotFormulaFixture();
    const detail = findPivotCell(fixture, "value", "North", "Apples");
    fixture.session.goTo("F1");
    fixture.session.beginEdit("=");

    fixture.session.pickFormulaReference(fixture.sheetId, detail);

    expect(fixture.session.snapshot().editing?.input).toBe(
      '=GETPIVOTDATA("Sum of Sales",$A$9,"Region","North","Product","Apples")',
    );
    fixture.session.finishFormulaReference();
    await commit(fixture, {row: 0, col: 5}, 10);

    const grandTotal = findPivotCell(fixture, "grandTotal");
    fixture.session.goTo("F2");
    fixture.session.beginEdit("=");
    fixture.session.pickFormulaReference(fixture.sheetId, grandTotal);

    expect(fixture.session.snapshot().editing?.input).toBe(
      '=GETPIVOTDATA("Sum of Sales",$A$9)',
    );
    fixture.session.finishFormulaReference();
    await commit(fixture, {row: 1, col: 5}, 35);
  });

  it("localizes generated references and qualifies cross-sheet anchors", async () => {
    const fixture = await createPivotFormulaFixture({
      localized: true,
    });
    expect(await fixture.session.execute({kind: "sheet.rename", sheetId: fixture.sheetId, name: "Pivot Data"})).toMatchObject({status: "committed"});
    expect(await fixture.session.createSheet("Analysis")).toMatchObject({status: "committed"});
    const formulaSheetId = fixture.session.snapshot().activeSheetId;
    fixture.session.activateSheet(formulaSheetId);
    fixture.session.goTo("A1");
    fixture.session.beginEdit("=");

    fixture.session.activateSheet(fixture.sheetId);
    fixture.session.pickFormulaReference(fixture.sheetId, 
      findPivotCell(fixture, "value", "North", "Apples"),
    );

    expect(fixture.session.snapshot().editing?.input).toBe(
      '=LIREDONNEESTABCROISDYNAMIQUE("Sum of Sales";\'Pivot Data\'!$A$9;"Region";"North";"Product";"Apples")',
    );
    fixture.session.finishFormulaReference();
    fixture.session.activateSheet(formulaSheetId);
    await commit(fixture, {row: 0, col: 0}, 10);
    expect(fixture.session.snapshot().workbook.cell(formulaSheetId, {row: 0, col: 0})?.input).toBe(
      '=GETPIVOTDATA("Sum of Sales",\'Pivot Data\'!$A$9,"Region","North","Product","Apples")',
    );
  });

  it("falls back to an ordinary reference for PivotTable headers", async () => {
    const fixture = await createPivotFormulaFixture();
    const rowHeader = findPivotCell(fixture, "rowFieldHeader");
    fixture.session.goTo("F1");
    fixture.session.beginEdit("=");

    fixture.session.pickFormulaReference(fixture.sheetId, rowHeader);

    expect(fixture.session.snapshot().editing?.input).toBe(`=${coordToLabel(rowHeader)}`);
  });

  it("falls back when the workbook does not register GETPIVOTDATA", async () => {
    const fixture = await createPivotFormulaFixture({
      withoutReferences: true,
    });
    const detail = findPivotCell(fixture, "value", "North", "Apples");
    fixture.session.goTo("F1");
    fixture.session.beginEdit("=");

    fixture.session.pickFormulaReference(fixture.sheetId, detail);

    expect(fixture.session.snapshot().editing?.input).toBe(`=${coordToLabel(detail)}`);
  });

  it("replaces a generated semantic reference with a normal range when dragging", async () => {
    const fixture = await createPivotFormulaFixture();
    const detail = findPivotCell(fixture, "value", "North", "Apples");
    fixture.session.goTo("F1");
    fixture.session.beginEdit("=");
    fixture.session.pickFormulaReference(fixture.sheetId, detail);

    const end = {
      row: detail.row,
      col: detail.col + 1,
    };
    fixture.session.pickFormulaReference(fixture.sheetId, end, true);

    expect(fixture.session.snapshot().editing?.input).toBe(
      `=${coordToLabel(detail)}:${coordToLabel(end)}`,
    );
  });
});
