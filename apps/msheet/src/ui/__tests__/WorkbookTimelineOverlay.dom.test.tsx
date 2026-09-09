// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {useSyncExternalStore} from "react";
import {createWorkbookSession, getWorkbookSlicerInsertionReadModel} from "@msheet/session";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {WorkbookSlicerOverlay} from "../WorkbookSlicerOverlay";
afterEach(cleanup);
async function fixture() {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Date\tSales\n45292\t10\n45306\t20\n45323\t30\n45383\t40");
  await session.execute({kind: "cells.format", sheetId, writes: [1, 2, 3, 4].map(row => ({row, col: 0, format: {displayFormat: "yyyy-mm-dd"}}))});
  expect((await session.execute({kind: "pivot.create", sheetId, name: "Dates", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}, fieldIds: ["date", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1");
  if (!read.enabled || !read.fields[0].timelineDefinition) throw new Error("Expected timeline insertion");
  expect(read.fields[1].timelineDefinition).toBeNull();
  expect((await session.execute({kind: "session.insertSlicer", expectedRevision: read.expectedRevision, definition: {...read.fields[0].timelineDefinition,
    anchor: {cell: {row: 3, col: 5}, offsetX: 0, offsetY: 0, width: 420, height: 190}}})).status).toBe("committed");
  return session;
}
it("selects timeline ranges and changes interval through semantic commands", async () => {
  const session = await fixture();
  function Host() {
    const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
    const frame = createWorkbookGridFrame(snapshot, {width: 1400, height: 700, scrollLeft: 0, scrollTop: 0});
    return <WorkbookSlicerOverlay frame={frame} model={frame.slicers} applyAnchor={command => session.execute(command).then(() => {})}
      dispatchCommand={command => {void session.execute(command);}} selectObject={id => session.selectSheetObject(id)} returnFocusToGrid={() => {}} />;
  }
  const view = render(<Host />);
  fireEvent.click(view.getByTestId("workbook-timeline-bucket-month:2024-02"));
  await waitFor(() => expect(view.getByTestId("workbook-timeline-bucket-month:2024-01").getAttribute("aria-pressed")).toBe("false"));
  fireEvent.click(view.getByTestId("workbook-timeline-bucket-month:2024-04"), {shiftKey: true});
  await waitFor(() => expect(view.getByTestId("workbook-timeline-bucket-month:2024-04").getAttribute("aria-pressed")).toBe("true"));
  fireEvent.change(view.getByRole("combobox", {name: "Timeline interval"}), {target: {value: "year"}});
  await waitFor(() => expect(view.getByTestId("workbook-timeline-bucket-year:2024")).toBeTruthy());
  fireEvent.click(view.getByRole("button", {name: "Clear slicer filter"}));
  await waitFor(() => expect((view.getByRole("button", {name: "Clear slicer filter"}) as HTMLButtonElement).disabled).toBe(true));
  session.dispose();
});
