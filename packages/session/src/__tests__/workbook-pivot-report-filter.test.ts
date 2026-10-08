import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotReportFilterHeaders, getWorkbookPivotReportFilterMenu, isWorkbookPivotReportFilterSelectionCurrent} from "../workbook-pivot-report-filter";
import {getWorkbookPivotFieldHeaderReadModels} from "../workbook-pivot-field-menu";
it("discovers visible report filters without reading members and opens only an enabled owner", async () => {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {});
  await session.pasteText("Region\tSales\nEast\t10\nWest\t20");
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [{kind: "items", id: "filter", fieldId: "region", mode: "exclude", items: []}],
      measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  const initial = session.snapshot(), members = vi.fn(initial.workbook.pivotMembers), snapshot = {...initial, workbook: {...initial.workbook, pivotMembers: members}};
  const range = {start: {row: 0, col: 0}, end: {row: 20, col: 15}};
  expect(getWorkbookPivotReportFilterHeaders(snapshot, range)).toMatchObject([{pivotId: "pivot-1", filterId: "filter", label: "Region", enabled: true, filtered: false}]);
  expect(getWorkbookPivotFieldHeaderReadModels(snapshot, range)[0].filtered).toBe(false);
  expect(members).not.toHaveBeenCalled();
  expect(getWorkbookPivotReportFilterHeaders(snapshot, {start: {row: 6, col: 0}, end: {row: 20, col: 15}})).toEqual([]);
  const menu = getWorkbookPivotReportFilterMenu(snapshot, "pivot-1", "filter")!;
  const opened = {activeSheetId: initial.activeSheetId, selection: initial.selection};
  expect(isWorkbookPivotReportFilterSelectionCurrent({...initial, selection: structuredClone(initial.selection)}, opened, "pivot-1")).toBe(true);
  expect(isWorkbookPivotReportFilterSelectionCurrent({...initial, activeSheetId: "other"}, opened, "pivot-1")).toBe(false);
  expect(menu.members.map(member => member.label)).toEqual(["East", "West"]); expect(members).toHaveBeenCalledTimes(1);
  await session.execute({...menu.target!, edit: {kind: "members", memberIndices: [0]}});
  expect(isWorkbookPivotReportFilterSelectionCurrent(session.snapshot(), opened, "pivot-1")).toBe(true);
  expect(getWorkbookPivotReportFilterHeaders(session.snapshot(), range)[0].filtered).toBe(true);
  expect(getWorkbookPivotFieldHeaderReadModels(session.snapshot(), range)[0].filtered).toBe(true);
  await session.selectCell("sheet-1", {row: 5, col: 5});
  expect(isWorkbookPivotReportFilterSelectionCurrent(session.snapshot(), opened, "pivot-1")).toBe(true);
  await session.selectCell("sheet-1", {row: 25, col: 12});
  expect(isWorkbookPivotReportFilterSelectionCurrent(session.snapshot(), opened, "pivot-1")).toBe(false);
  session.beginEdit("x"); expect(getWorkbookPivotReportFilterMenu(session.snapshot(), "pivot-1", "filter")).toBeNull(); session.cancelEdit();
  await session.createSheet("Other");
  expect(getWorkbookPivotReportFilterHeaders(session.snapshot(), range)).toEqual([]);
  expect(getWorkbookPivotReportFilterMenu(session.snapshot(), "pivot-1", "filter")).toBeNull();
  session.dispose();
});
