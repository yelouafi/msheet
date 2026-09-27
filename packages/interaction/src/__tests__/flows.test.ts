import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {createSelection} from "@msheet/core/selection";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
vi.mock("@msheet/workbook", () => {throw Error("Current interaction flows must not load the legacy workbook");});
vi.mock("@msheet/session", () => {throw Error("Current interaction flows must use the runtime session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "../index";

const sheetId = "sheet-1";
describe("headless spreadsheet flows", () => {
  let session: ReturnType<typeof createWorkbookSession>, controller: WorkbookInteractionController;
  beforeEach(() => {
    session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
    controller = new WorkbookInteractionController(session, error => {throw error;});
  });
  afterEach(() => {controller.dispose(); session.dispose();});
  async function seed(rows: string[][]) {
    expect((await session.pasteText(rows.map(row => row.join("\t")).join("\n"))).status).toBe("committed");
  }
  function select(row: number, col: number) {session.select(session.snapshot().activeSheetId, createSelection({row, col}));}
  function value(row: number, col: number, sheet = sheetId) {
    const value = session.snapshot().workbook.cell(sheet, {row, col})?.value;
    return value && typeof value === "object" && value.kind === "number" ? value.value : value ?? null;
  }
  async function handled(result: ReturnType<WorkbookInteractionController["handleGridKey"]>) {
    expect(result).not.toBeNull(); return await result;
  }
  async function click(row: number, col: number, sheet = sheetId) {
    await controller.beginCellPointer(1, sheet, {row, col}); controller.endCellPointer(1);
  }

  it("builds a formula through typing, ref clicks, and commit", async () => {
    await seed([["10", "20"]]); select(0, 2);
    await handled(controller.handleGridKey({key: "="})); await click(0, 0);
    session.insertEditText("+"); await click(0, 1);
    expect(session.snapshot().editing?.input).toBe("=A1+B1");
    await handled(controller.handleEditorKey({key: "Enter"}, "cell"));
    expect(value(0, 2)).toBe(30);
    expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 2});
  });

  it("points formula clicks at PivotTable values through GETPIVOTDATA", async () => {
    await seed([["Region", "Sales"], ["North", "10"], ["South", "20"]]);
    expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [],
        measures: [{id: "interaction-sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const result = session.snapshot().workbook.document().results.pivots["pivot-1"];
    const cell = result.layout.cells.find(cell => cell.role === "value" && cell.coordinates?.row[0]?.displayValue === "North");
    if (!cell) throw Error("Expected PivotTable value cell");
    select(4, 5); await handled(controller.handleGridKey({key: "="}));
    await controller.beginCellPointer(1, sheetId, {row: 8 + cell.offset.row, col: cell.offset.col});
    expect(controller.getState()).toMatchObject({keyboardTarget: "editor", formulaReferencePointerId: 1});
    expect(session.snapshot().editing?.input).toBe('=GETPIVOTDATA("Sum of Sales",$A$9,"Region","North")');
    controller.endCellPointer(1);
    expect(controller.getState().formulaReferencePointerId).toBeNull();
    await handled(controller.handleEditorKey({key: "Enter"}, "cell")); expect(value(4, 5)).toBe(10);
  });

  it("inserts a workbook name when clicking an exactly named cell reference", async () => {
    await seed([["10"]]);
    expect((await session.execute({kind: "name.setRange", name: "Revenue", sheetId, start: {row: 0, col: 0}})).status).toBe("committed");
    select(0, 1); await handled(controller.handleGridKey({key: "="})); await click(0, 0);
    expect(session.snapshot().editing?.input).toBe("=Revenue");
    await handled(controller.handleEditorKey({key: "Enter"}, "cell")); expect(value(0, 1)).toBe(10);
  });

  it("builds a range formula through arrow-based ref insertion", async () => {
    await seed([["5"], ["10"], ["15"]]); select(3, 0);
    await handled(controller.handleGridKey({key: "="})); session.insertEditText("SUM(");
    await handled(controller.handleEditorKey({key: "ArrowUp"}, "cell"));
    await handled(controller.handleEditorKey({key: "ArrowUp", shift: true}, "cell"));
    expect(session.snapshot().editing?.input).toBe("=SUM(A3:A2"); session.insertEditText(")");
    await handled(controller.handleEditorKey({key: "Enter"}, "cell")); expect(value(3, 0)).toBe(25);
    expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 0});
  });

  it("inserts a workbook name when arrow navigation matches a named range exactly", async () => {
    await seed([[""], ["10"], ["15"]]);
    expect((await session.execute({kind: "name.setRange", name: "Sales", sheetId, start: {row: 1, col: 0}, end: {row: 2, col: 0}})).status).toBe("committed");
    select(3, 0); await handled(controller.handleGridKey({key: "="})); session.insertEditText("SUM(");
    await handled(controller.handleEditorKey({key: "ArrowUp"}, "cell")); expect(session.snapshot().editing?.input).toBe("=SUM(A3");
    await handled(controller.handleEditorKey({key: "ArrowUp", shift: true}, "cell")); expect(session.snapshot().editing?.input).toBe("=SUM(Sales");
    session.insertEditText(")"); await handled(controller.handleEditorKey({key: "Enter"}, "cell")); expect(value(3, 0)).toBe(25);
  });

  it("keeps editing on the original sheet while inserting a cross-sheet ref", async () => {
    await seed([["50"]]); await session.createSheet("Sheet2"); const second = session.snapshot().activeSheetId; select(0, 0);
    await handled(controller.handleGridKey({key: "="})); session.activateSheet(sheetId); await click(0, 0);
    expect(session.snapshot().editing?.input).toBe("=Sheet1!A1");
    expect(session.snapshot().editing?.sheetId).toBe(second);
    session.insertEditText("+1"); session.activateSheet(second);
    await handled(controller.handleEditorKey({key: "Enter"}, "formulaBar"));
    expect(session.snapshot().workbook.cell(second, {row: 0, col: 0})?.input).toBe("=Sheet1!A1+1");
    expect(value(0, 0, second)).toBe(51);
  });

  it("copies, navigates, pastes, then undoes and redoes the flow", async () => {
    await seed([["A", "B"]]); session.goTo("A1:B1");
    const copied = controller.handleCopyRange("grid");
    if (copied?.status !== "copied") throw Error("Expected captured copy");
    for (const key of ["ArrowDown", "ArrowDown", "ArrowRight", "ArrowRight"]) await handled(controller.handleGridKey({key}));
    const before = session.snapshot().workbook.document();
    expect((await controller.handlePasteCaptured("grid", copied.clipboard))?.status).toBe("committed");
    expect(value(2, 2)).toBe("A"); expect(value(2, 3)).toBe("B"); const after = session.snapshot().workbook.document();
    await session.undo(); expect(value(2, 2)).toBeNull(); expect(value(2, 3)).toBeNull();
    expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(value(2, 2)).toBe("A"); expect(value(2, 3)).toBe("B");
    expect(session.snapshot().workbook.document()).toEqual(after);
  });
});
