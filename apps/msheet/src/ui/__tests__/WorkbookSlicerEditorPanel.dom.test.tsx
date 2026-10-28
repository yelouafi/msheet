// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import userEvent from "@testing-library/user-event";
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
const nameInput = (view: ReturnType<typeof render>) => view.getByTestId("workbook-slicer-name") as HTMLInputElement;

it("edits connections, renames and deletes the selected slicer with exact undo", async () => {
  const session = await fixture(), before = session.snapshot().workbook.document(), close = vi.fn();
  const view = render(<WorkbookSlicerEditorPanel session={session} objectId="object-1" onClose={close} />);
  expect(view.getByTestId("panel-target").textContent).toBe("Amounts · Sheet1");
  fireEvent.click(view.getByTestId("workbook-slicer-connection-pivot-2"));
  await waitFor(() => expect((view.getByTestId("workbook-slicer-connection-pivot-2") as HTMLInputElement).checked).toBe(false));
  expect((view.getByTestId("workbook-slicer-connection-pivot-1") as HTMLInputElement).disabled).toBe(true);
  expect(view.queryByRole("button", {name: "Apply"})).toBeNull();
  fireEvent.change(nameInput(view), {target: {value: "Chosen amounts"}});
  fireEvent.keyDown(nameInput(view), {key: "Enter"});
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.name).toBe("Chosen amounts"));
  fireEvent.click(view.getByRole("button", {name: "Delete"}));
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")).toBeUndefined());
  expect(close).toHaveBeenCalled();
  await act(async () => {for (let i = 0; i < 3; i++) await session.undo();});
  expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});

it("renames on blur and shows the restored name after undo", async () => {
  const session = await fixture(), view = render(<WorkbookSlicerEditorPanel session={session} objectId="object-1" onClose={() => {}} />);
  const prior = session.snapshot().workbook.object("object-1");
  fireEvent.change(nameInput(view), {target: {value: "Totals"}});
  fireEvent.blur(nameInput(view));
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.name).toBe("Totals"));
  expect(nameInput(view).value).toBe("Totals");
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.object("object-1")).toEqual(prior);
  await waitFor(() => expect(nameInput(view).value).toBe("Amounts"));
  session.dispose();
});

it("runs a connection click after the rename its blur committed, against the fresh revision", async () => {
  const user = userEvent.setup();
  const session = await fixture(), depth = session.snapshot().history.undoDepth;
  const view = render(<WorkbookSlicerEditorPanel session={session} objectId="object-1" onClose={() => {}} />);
  await user.clear(nameInput(view)); await user.type(nameInput(view), "Periods");
  await user.click(view.getByTestId("workbook-slicer-connection-pivot-2"));
  await waitFor(() => expect(session.snapshot().history.undoDepth).toBe(depth + 2));
  const slicer = session.snapshot().workbook.object("object-1");
  expect(slicer?.name).toBe("Periods");
  expect(slicer?.kind === "slicer" ? slicer.slicer.pivotTableIds : "not a slicer").toEqual(["pivot-1"]);
  expect(view.queryByRole("alert")).toBeNull();
  session.dispose();
});

it("a same-name commit adds no history entry", async () => {
  const session = await fixture(), view = render(<WorkbookSlicerEditorPanel session={session} objectId="object-1" onClose={() => {}} />);
  const depth = session.snapshot().history.undoDepth, revision = session.snapshot().workbook.revision;
  fireEvent.change(nameInput(view), {target: {value: " Amounts "}});
  await act(async () => {fireEvent.keyDown(nameInput(view), {key: "Enter"});});
  await waitFor(() => expect(nameInput(view).value).toBe("Amounts"));
  expect(session.snapshot().history.undoDepth).toBe(depth);
  expect(session.snapshot().workbook.revision).toBe(revision);
  session.dispose();
});

it("keeps a stale name draft with its error until Escape reverts it, then renames against the current revision", async () => {
  const session = await fixture(), view = render(<WorkbookSlicerEditorPanel session={session} objectId="object-1" onClose={() => {}} />);
  fireEvent.change(nameInput(view), {target: {value: "Draft"}});
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "new revision"}]});});
  fireEvent.keyDown(nameInput(view), {key: "Enter"});
  await view.findByRole("alert");
  expect(session.snapshot().workbook.object("object-1")?.name).toBe("Amounts");
  expect(nameInput(view).value).toBe("Draft");
  expect(nameInput(view).getAttribute("aria-invalid")).toBe("true");
  fireEvent.keyDown(nameInput(view), {key: "Escape"});
  expect(nameInput(view).value).toBe("Amounts");
  expect(view.queryByRole("alert")).toBeNull();
  fireEvent.change(nameInput(view), {target: {value: "Fresh"}});
  fireEvent.keyDown(nameInput(view), {key: "Enter"});
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.name).toBe("Fresh"));
  session.dispose();
});

it("reports a deleted slicer as a lost target and an inactive sheet as a close", async () => {
  const session = await fixture(), close = vi.fn(), lost = vi.fn();
  const view = render(<WorkbookSlicerEditorPanel session={session} objectId="object-1" onClose={close} onTargetLost={lost} />);
  await act(async () => {session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});});
  expect(close).toHaveBeenCalledTimes(1);
  expect(lost).not.toHaveBeenCalled();
  expect(view.getByTestId("workbook-slicer-editor")).toBeTruthy();
  await act(async () => {await session.execute({kind: "slicer.delete", objectIds: ["object-1"]});});
  expect(lost).toHaveBeenCalledTimes(1);
  expect(view.queryByTestId("workbook-slicer-editor")).toBeNull();
  session.dispose();
});
