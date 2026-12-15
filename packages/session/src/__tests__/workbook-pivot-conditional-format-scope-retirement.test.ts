import {presentCellFormat} from "@msheet/core/cell-format";
import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, createWorkbookConditionalFormatEditor} from "../runtime";

it("authors a conditional-format rule from the selected Pivot measure scope with exact history", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
    session.goTo("A1");
    const insertion = createWorkbookPivotInsertion(session);
    try {
      expect((await insertion.submit({name: "Sales report", destination: {kind: "newSheet", name: "Report"}, initialFieldPlacement: "automatic"})).status).toBe("committed");
    } finally {insertion.dispose();}
    session.goTo("C2");
    const editor = createWorkbookConditionalFormatEditor(session);
    try {
      const before = session.snapshot().workbook.document();
      const report = session.snapshot().workbook.pivotEditor("pivot-1")!.report;
      const measure = report.definition.measures.find(measure => measure.sourceFieldId === "field-3")!;
      const option = editor.readPanel()?.pivotScopeOption;
      expect(option).toEqual({measureCaption: "Sum of Sales", pivotTableName: "Report!Sales report", scope: {kind: "pivotTableValues", pivotTableId: report.id, measureId: measure.id}});
      expect(await editor.dispatchRuleCommand({kind: "addGreaterThanConditionalFormatRule", value: 25, format: {bgColor: "#ffcccc"}, scope: option!.scope})).toBe(true);
      const rule = session.snapshot().workbook.sheet("sheet-2").conditionalFormats![0];
      expect(rule.scope).toEqual(option!.scope);
      expect(rule.ranges.length).toBeGreaterThan(0);
      expect(editor.getPivotScopeReadModel(rule.scope!)).toEqual(option);
      expect(presentCellFormat(session.snapshot().workbook.format("sheet-2", {row: 1, col: 2}).format)?.bgColor).not.toBe("#ffcccc");
      expect(presentCellFormat(session.snapshot().workbook.format("sheet-2", {row: 2, col: 2}).format)?.bgColor).toBe("#ffcccc");
      const after = session.snapshot().workbook.document();
      await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
      await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    } finally {editor.dispose();}
  } finally {session.dispose();}
});
