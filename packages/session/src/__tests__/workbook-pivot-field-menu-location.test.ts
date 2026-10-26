import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotFieldHeaderReadModels, getWorkbookPivotFieldMenuLocation} from "../workbook-pivot-field-menu";

it("locates the grid menu that edits a field list item's filter", async () => {
  const session = createWorkbookSession({rows: 40, cols: 25}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tRegion\tSales\nJan\tEast\t10\nJan\tWest\t20\nFeb\tEast\t30");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 6},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["month", "region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: ["region"], filters: [{id: "sales-filter", kind: "items", fieldId: "sales", mode: "exclude", items: []}],
      measures: [{id: "sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const snapshot = session.snapshot(), range = snapshot.workbook.pivotReports()[0]!.range!;
  const rows = getWorkbookPivotFieldMenuLocation(snapshot, "pivot-1", "rows", "month");
  const columns = getWorkbookPivotFieldMenuLocation(snapshot, "pivot-1", "columns", "region");
  expect(rows).toMatchObject({sheetId, pivotId: "pivot-1", cell: {row: 9, col: 6}, hidden: null});
  expect(columns).toMatchObject({sheetId, pivotId: "pivot-1", cell: {row: 8, col: 6}});
  // Each location is a header whose grid menu lists the field.
  for (const location of [rows!, columns!]) {
    const headers = getWorkbookPivotFieldHeaderReadModels(snapshot, {start: location.cell, end: location.cell});
    expect(headers).toHaveLength(1);
    expect(headers[0]!.fields.map(field => field.id)).toContain(location.menuFieldId);
  }
  expect(getWorkbookPivotFieldMenuLocation(snapshot, "pivot-1", "filters", "sales-filter"))
    .toEqual({sheetId, pivotId: "pivot-1", filterId: "sales-filter", menuFieldId: null, hidden: null, cell: {row: range.start.row, col: range.end.col}});
  expect(getWorkbookPivotFieldMenuLocation(snapshot, "pivot-1", "values", "sum")).toBeNull();
  // Values items have no filter menu, even under an id that names a row field.
  expect(getWorkbookPivotFieldMenuLocation(snapshot, "pivot-1", "values", "month")).toBeNull();
  expect(getWorkbookPivotFieldMenuLocation(snapshot, "pivot-1", "rows", "sales")).toBeNull();
  expect(getWorkbookPivotFieldMenuLocation(snapshot, "pivot-1", "filters", "missing")).toBeNull();
  session.dispose();
});

it("reports a menu cell on a hidden row or column as hidden, since the grid draws no button there", async () => {
  const session = createWorkbookSession({rows: 40, cols: 25}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tRegion\tSales\nJan\tEast\t10\nJan\tWest\t20\nFeb\tEast\t30");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 6},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["month", "region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: ["region"], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const hide = async (axis: "row" | "column", index: number) => {
    const cell = axis === "row" ? {row: index, col: 0} : {row: 0, col: index};
    session.select(sheetId, {activeCell: cell, ranges: [{start: cell, end: cell}]});
    expect((await session.execute({kind: "session.setSelectedAxisVisibility", axis, operation: "hide"})).status).toBe("committed");
  };
  await hide("row", 9);
  const location = (area: "rows" | "columns", item: string) => getWorkbookPivotFieldMenuLocation(session.snapshot(), "pivot-1", area, item);
  expect(location("rows", "month")).toMatchObject({cell: {row: 9, col: 6}, hidden: "row"});
  expect(location("columns", "region")).toMatchObject({cell: {row: 8, col: 6}, hidden: null});
  await session.undo();
  await hide("column", 6);
  expect(location("rows", "month")).toMatchObject({cell: {row: 9, col: 6}, hidden: "column"});
  session.dispose();
});
