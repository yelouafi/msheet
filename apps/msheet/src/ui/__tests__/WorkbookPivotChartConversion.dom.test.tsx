// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession, getWorkbookPivotChartInsertionReadModel} from "@msheet/session";
import {WorkbookChartEditorPanel} from "../WorkbookChartEditorPanel";
afterEach(cleanup);
async function fixture() {
  const session = createWorkbookSession({rows: 40, cols: 20}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  expect((await session.execute({kind: "pivot.create", name: "Revenue", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = getWorkbookPivotChartInsertionReadModel(session.snapshot(), "pivot-1");
  if (!read.enabled) throw new Error("Expected PivotChart insertion");
  expect((await session.execute({kind: "session.insertChart", expectedRevision: read.expectedRevision,
    definition: {...read.definition, anchor: {cell: {row: 5, col: 8}, offsetX: 0, offsetY: 0, width: 520, height: 340}}})).status).toBe("committed");
  return session;
}
it("converts from the managed chart editor to editable regular source controls", async () => {
  const session = await fixture();
  const view = render(<WorkbookChartEditorPanel session={session} objectId="object-1" onClose={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByTestId("pivot-chart-convert"));
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.chart?.pivotChart).toBe(false));
  expect(view.queryByTestId("pivot-chart-managed-data")).toBeNull(); session.dispose();
});
