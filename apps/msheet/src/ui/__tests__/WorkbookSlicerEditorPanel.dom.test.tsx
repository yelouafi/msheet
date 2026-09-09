// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookSlicerEditorPanel} from "../WorkbookSlicerEditorPanel";
afterEach(cleanup);
async function fixture() {
  const runtime = createWorkbookSession({rows: 20, cols: 15}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Other", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition, source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1", "pivot-2"]}}})).status).toBe("committed");
  return runtime;
}

it("edits connections, renames and deletes the selected slicer with exact undo", async () => {
  const session = await fixture(), before = session.snapshot().workbook.document(), close = vi.fn();
  const view = render(<WorkbookSlicerEditorPanel session={session} objectId="object-1" onClose={close} />);
  fireEvent.click(view.getByTestId("workbook-slicer-connection-pivot-2"));
  await waitFor(() => expect((view.getByTestId("workbook-slicer-connection-pivot-2") as HTMLInputElement).checked).toBe(false));
  expect((view.getByTestId("workbook-slicer-connection-pivot-1") as HTMLInputElement).disabled).toBe(true);
  fireEvent.change(view.getByTestId("workbook-slicer-name"), {target: {value: "Chosen amounts"}});
  fireEvent.submit(view.getByTestId("workbook-slicer-name").closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.name).toBe("Chosen amounts"));
  fireEvent.click(view.getByRole("button", {name: "Delete"}));
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")).toBeUndefined());
  expect(close).toHaveBeenCalled();
  await act(async () => {for (let i = 0; i < 3; i++) await session.undo();});
  expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});

it("lets a stale name draft be cancelled and retried against the current revision", async () => {
  const session = await fixture(), view = render(<WorkbookSlicerEditorPanel session={session} objectId="object-1" onClose={() => {}} />);
  fireEvent.change(view.getByTestId("workbook-slicer-name"), {target: {value: "Draft"}});
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "new revision"}]});});
  fireEvent.submit(view.getByTestId("workbook-slicer-name").closest("form")!);
  await view.findByRole("alert");
  expect(session.snapshot().workbook.object("object-1")?.name).toBe("Amounts");
  fireEvent.click(view.getByRole("button", {name: "Cancel"}));
  fireEvent.change(view.getByTestId("workbook-slicer-name"), {target: {value: "Fresh"}});
  fireEvent.submit(view.getByTestId("workbook-slicer-name").closest("form")!);
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.name).toBe("Fresh"));
  session.dispose();
});
