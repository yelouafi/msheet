import { beforeEach, describe, expect, it } from "vitest";
import type { CellValue } from "@msheet/core/types";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { SpreadsheetSession } from "@msheet/session";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type PivotDefinition,
} from "@msheet/workbook";
import {
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { SpreadsheetInteractionController } from "../InteractionController";

function unwrapCellValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  const materialized = materializeFormulaResult(value);
  return isNumericValue(materialized)
    ? numericToApproxNumber(materialized)
    : materialized;
}

function createHarness() {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
  });
  const session = new SpreadsheetSession(engine);
  const controller = new SpreadsheetInteractionController(session);
  return { engine, session, controller };
}

function cellValue(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  row: number,
  col: number,
) {
  return unwrapCellValue(
    engine.getCellData(session.getState().activeSheetId, row, col)?.value ?? null,
  );
}

describe("headless spreadsheet flows", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;
  let controller: SpreadsheetInteractionController;

  beforeEach(() => {
    ({ engine, session, controller } = createHarness());
  });

  it("builds a formula through typing, ref clicks, and commit", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 0, 1, "20");
    session.selection.setActiveCell({ row: 0, col: 2 });

    expect(controller.handleGridKey({ key: "=" })).toBe(true);
    controller.pointerDownOnCell({ row: 0, col: 0 });
    controller.pointerUp();

    session.editor.insertText("+");

    controller.pointerDownOnCell({ row: 0, col: 1 });
    controller.pointerUp();

    expect(session.getState().editValue).toBe("=A1+B1");
    expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBe(true);
    expect(cellValue(engine, session, 0, 2)).toBe(30);
    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 2 });
  });

  it("points formula clicks at PivotTable values through GETPIVOTDATA", () => {
    const sheetId = session.getState().activeSheetId;
    [
      ["Region", "Sales"],
      ["North", "10"],
      ["South", "20"],
    ].forEach((values, row) => {
      values.forEach((value, col) => engine.setCellInput(sheetId, row, col, value));
    });
    const sourceId = "interaction-pivot-source";
    engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    }));
    const definition: PivotDefinition = {
      rowFieldIds: [`${sourceId}:field:1`],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "interaction-sales-sum",
        sourceFieldId: `${sourceId}:field:2`,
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
    const result = engine.getPivotTableResultState(created.pivotTable.id);
    const valueCell = result?.layout?.cells.find((cell) => (
      cell.role === "value"
      && cell.coordinates?.row[0]?.displayValue === "North"
    ));
    if (!valueCell || !result?.region) throw new Error("Expected PivotTable value cell");
    const target = {
      row: result.region.anchor.row + valueCell.offset.row,
      col: result.region.anchor.col + valueCell.offset.col,
    };

    session.selection.setActiveCell({ row: 4, col: 5 });
    expect(controller.handleGridKey({ key: "=" })).toBe(true);
    controller.pointerDownOnCell(target);

    expect(controller.getState()).toMatchObject({
      keyboardTarget: "editor",
      pointerMode: "formulaRef",
    });
    expect(session.getState().editValue).toBe(
      '=GETPIVOTDATA("Sum of Sales",$A$9,"Region","North")',
    );

    controller.pointerUp();
    expect(controller.getState().pointerMode).toBe("idle");
    expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBe(true);
    expect(cellValue(engine, session, 4, 5)).toBe(10);
  });

  it("inserts a workbook name when clicking an exactly named cell reference", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.defineNamedRange("Revenue", {
      sheetId,
      start: { row: 0, col: 0 },
    });
    session.selection.setActiveCell({ row: 0, col: 1 });

    expect(controller.handleGridKey({ key: "=" })).toBe(true);
    controller.pointerDownOnCell({ row: 0, col: 0 });
    controller.pointerUp();

    expect(session.getState().editValue).toBe("=Revenue");
    expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBe(true);
    expect(cellValue(engine, session, 0, 1)).toBe(10);
  });

  it("builds a range formula through arrow-based ref insertion", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "5");
    engine.setCellInput(sheetId, 1, 0, "10");
    engine.setCellInput(sheetId, 2, 0, "15");
    session.selection.setActiveCell({ row: 3, col: 0 });

    expect(controller.handleGridKey({ key: "=" })).toBe(true);
    session.editor.insertText("SUM(");

    expect(controller.handleEditorKey({ key: "ArrowUp" }, "cell")).toBe(true);
    expect(controller.handleEditorKey({ key: "ArrowUp", shift: true }, "cell")).toBe(true);
    expect(session.getState().editValue).toBe("=SUM(A3:A2");

    session.editor.insertText(")");

    expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBe(true);
    expect(cellValue(engine, session, 3, 0)).toBe(25);
    expect(session.getState().selection.activeCell).toEqual({ row: 4, col: 0 });
  });

  it("inserts a workbook name when arrow navigation matches a named range exactly", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 1, 0, "10");
    engine.setCellInput(sheetId, 2, 0, "15");
    engine.defineNamedRange("Sales", {
      sheetId,
      start: { row: 1, col: 0 },
      end: { row: 2, col: 0 },
    });
    session.selection.setActiveCell({ row: 3, col: 0 });

    expect(controller.handleGridKey({ key: "=" })).toBe(true);
    session.editor.insertText("SUM(");

    expect(controller.handleEditorKey({ key: "ArrowUp" }, "cell")).toBe(true);
    expect(session.getState().editValue).toBe("=SUM(A3");

    expect(controller.handleEditorKey({ key: "ArrowUp", shift: true }, "cell")).toBe(true);
    expect(session.getState().editValue).toBe("=SUM(Sales");

    session.editor.insertText(")");

    expect(controller.handleEditorKey({ key: "Enter" }, "cell")).toBe(true);
    expect(cellValue(engine, session, 3, 0)).toBe(25);
  });

  it("keeps editing on the original sheet while inserting a cross-sheet ref", () => {
    const sheet1Id = session.getState().activeSheetId;
    engine.setCellInput(sheet1Id, 0, 0, "50");

    session.sheets.addSheet();
    const sheet2Id = session.getState().activeSheetId;
    session.selection.setActiveCell({ row: 0, col: 0 });

    expect(controller.handleGridKey({ key: "=" })).toBe(true);

    session.sheets.setActiveSheet(sheet1Id);
    controller.pointerDownOnCell({ row: 0, col: 0 });
    controller.pointerUp();
    expect(session.getState().editValue).toBe("=Sheet1!A1");

    session.editor.insertText("+1");
    session.sheets.setActiveSheet(sheet2Id);

    expect(controller.handleEditorKey({ key: "Enter" }, "formulaBar")).toBe(true);
    expect(engine.getCellData(sheet2Id, 0, 0)?.input).toBe("=Sheet1!A1+1");
    expect(unwrapCellValue(engine.getCellData(sheet2Id, 0, 0)?.value ?? null)).toBe(51);
  });

  it("copies, navigates, pastes, then undoes and redoes the flow", () => {
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.copy();

    expect(controller.handleGridKey({ key: "ArrowDown" })).toBe(true);
    expect(controller.handleGridKey({ key: "ArrowDown" })).toBe(true);
    expect(controller.handleGridKey({ key: "ArrowRight" })).toBe(true);
    expect(controller.handleGridKey({ key: "ArrowRight" })).toBe(true);

    session.clipboard.paste();
    expect(cellValue(engine, session, 2, 2)).toBe("A");
    expect(cellValue(engine, session, 2, 3)).toBe("B");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(cellValue(engine, session, 2, 2)).toBeNull();
    expect(cellValue(engine, session, 2, 3)).toBeNull();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(cellValue(engine, session, 2, 2)).toBe("A");
    expect(cellValue(engine, session, 2, 3)).toBe("B");
  });
});
