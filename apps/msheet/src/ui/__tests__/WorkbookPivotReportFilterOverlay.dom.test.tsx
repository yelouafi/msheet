// @vitest-environment jsdom
import {useSyncExternalStore} from "react";
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {WorkbookPivotReportFilterOverlay} from "../WorkbookPivotReportFilterOverlay";
afterEach(cleanup);
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 15}, error => {throw error;});
  await session.pasteText("Region\tSales\nEast\t20\nWest\t30");
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [{kind: "items", id: "filter", fieldId: "region", mode: "exclude", items: []}],
      measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  const onError = vi.fn();
  function Host() {const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), frame = createWorkbookGridFrame(snapshot, {width: 900, height: 400, scrollLeft: 0, scrollTop: 0});
    return <WorkbookPivotReportFilterOverlay models={frame.pivotReportFilters} snapshot={snapshot} session={session} onError={onError} />;}
  const view = render(<Host />), trigger = view.getByTestId("pivot-table-filter-anchor-filter");
  return {session, view, trigger, onError};
}
it("stages report-filter choices with contained keyboard focus and exact history", async () => {
  const {session, view, trigger, onError} = await fixture(), before = session.snapshot().workbook.document();
  expect(trigger.dataset.filterActive).toBe("false"); fireEvent.click(trigger);
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("pivot-table-filter-search")));
  const cancel = view.getByTestId("pivot-table-filter-cancel"); cancel.focus(); fireEvent.keyDown(cancel, {key: "Tab"});
  expect(document.activeElement).toBe(view.getByTestId("pivot-table-filter-search"));
  fireEvent.keyDown(document.activeElement!, {key: "Tab", shiftKey: true}); expect(document.activeElement).toBe(cancel);
  fireEvent.click(view.getByRole("checkbox", {name: "West"})); expect(session.snapshot().workbook.document()).toEqual(before);
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await waitFor(() => expect(view.queryByTestId("pivot-table-filter-menu")).toBeNull());
  await waitFor(() => expect(document.activeElement).toBe(trigger));
  fireEvent.click(trigger); expect((view.getByRole("checkbox", {name: "West"}) as HTMLInputElement).checked).toBe(true);
  fireEvent.click(view.getByRole("checkbox", {name: "West"})); fireEvent.click(view.getByTestId("pivot-table-filter-apply"));
  await waitFor(() => expect(view.queryByTestId("pivot-table-filter-menu")).toBeNull());
  expect(trigger.dataset.filterActive).toBe("true");
  expect(session.snapshot().workbook.document().results.pivots["pivot-1"]!.result.rowTree.map(node => node.displayValue)).toEqual(["East"]);
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
  fireEvent.click(trigger);
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 12, col: 0, input: "edit"}]});});
  expect(view.queryByTestId("pivot-table-filter-menu")).toBeNull();
  expect(onError).not.toHaveBeenCalled(); view.unmount(); session.dispose();
});
it("keeps a new menu when an older submission settles", async () => {
  const existing = await fixture(), session = existing.session; existing.view.unmount();
  const snapshot = session.snapshot(), frame = createWorkbookGridFrame(snapshot, {width: 900, height: 400, scrollLeft: 0, scrollTop: 0});
  let release!: (result: Awaited<ReturnType<typeof session.execute>>) => void;
  const host = {...session, execute: vi.fn(() => new Promise<Awaited<ReturnType<typeof session.execute>>>(resolve => {release = resolve;}))};
  const view = render(<WorkbookPivotReportFilterOverlay models={frame.pivotReportFilters} snapshot={snapshot} session={host} onError={() => {}} />);
  const trigger = view.getByTestId("pivot-table-filter-anchor-filter");
  fireEvent.click(trigger); fireEvent.click(view.getByRole("checkbox", {name: "West"})); fireEvent.click(view.getByTestId("pivot-table-filter-apply"));
  expect(host.execute).toHaveBeenCalledOnce(); fireEvent.click(trigger); fireEvent.click(trigger);
  await act(async () => {release({status: "unchanged", snapshot: snapshot.workbook});});
  expect(view.getByTestId("pivot-table-filter-menu")).toBeTruthy();
  expect((view.getByTestId("pivot-table-filter-search") as HTMLInputElement).disabled).toBe(false);
  view.unmount(); session.dispose();
});

it("clears an applied report filter and restores it exactly on undo", async () => {
  const {session, view, trigger, onError} = await fixture();
  fireEvent.click(trigger);
  expect((view.getByRole("button", {name: "Clear filter"}) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(view.getByRole("checkbox", {name: "West"}));
  fireEvent.click(view.getByTestId("pivot-table-filter-apply"));
  await waitFor(() => expect(view.queryByTestId("pivot-table-filter-menu")).toBeNull());
  const before = session.snapshot();
  fireEvent.click(trigger);
  fireEvent.click(view.getByRole("button", {name: "Clear filter"}));
  await waitFor(() => expect(view.queryByTestId("pivot-table-filter-menu")).toBeNull());
  expect(trigger.dataset.filterActive).toBe("false");
  expect(document.activeElement).toBe(trigger);
  expect(session.snapshot().workbook.document().results.pivots["pivot-1"]!.result.rowTree.map(node => node.displayValue)).toEqual(["East", "West"]);
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  const after = session.snapshot().workbook.document();
  await act(async () => {await session.undo();});
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await act(async () => {await session.redo();});
  expect(session.snapshot().workbook.document()).toEqual(after);
  expect(onError).not.toHaveBeenCalled(); view.unmount(); session.dispose();
});
it("keeps a rejected clear open with localized feedback and allows retry", async () => {
  const existing = await fixture(), session = existing.session;
  fireEvent.click(existing.trigger); fireEvent.click(existing.view.getByRole("checkbox", {name: "West"}));
  fireEvent.click(existing.view.getByTestId("pivot-table-filter-apply"));
  await waitFor(() => expect(existing.view.queryByTestId("pivot-table-filter-menu")).toBeNull());
  existing.view.unmount();
  const before = session.snapshot(), frame = createWorkbookGridFrame(before, {width: 900, height: 400, scrollLeft: 0, scrollTop: 0});
  const execute = vi.fn().mockResolvedValueOnce({status: "rejected", code: "overlap", message: "Internal overlap detail"})
    .mockImplementation((command: Parameters<typeof session.execute>[0]) => session.execute(command));
  const view = render(<WorkbookPivotReportFilterOverlay models={frame.pivotReportFilters} snapshot={before}
    session={{...session, execute}} onError={() => {}} />);
  fireEvent.click(view.getByTestId("pivot-table-filter-anchor-filter"));
  fireEvent.click(view.getByRole("button", {name: "Clear filter"}));
  await waitFor(() => expect(view.getByRole("alert").textContent).toBe("The PivotTable field layout could not be updated."));
  expect(view.getByTestId("pivot-table-filter-menu")).toBeTruthy();
  expect((view.getByRole("checkbox", {name: "West"}) as HTMLInputElement).checked).toBe(false);
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().history).toEqual(before.history);
  fireEvent.click(view.getByRole("button", {name: "Clear filter"}));
  await waitFor(() => expect(view.queryByTestId("pivot-table-filter-menu")).toBeNull());
  expect(execute).toHaveBeenCalledTimes(2);
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  view.unmount(); session.dispose();
});

it("applies an empty staged selection and restores all records through undo", async () => {
  const {session, view, trigger, onError} = await fixture();
  try {
    const before = session.snapshot();
    fireEvent.click(trigger);
    fireEvent.click(view.getByTestId("pivot-table-filter-select-all"));
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect((view.getByTestId("pivot-table-filter-apply") as HTMLButtonElement).disabled).toBe(false);
    fireEvent.click(view.getByTestId("pivot-table-filter-apply"));
    await waitFor(() => expect(view.queryByTestId("pivot-table-filter-menu")).toBeNull());
    const after = session.snapshot();
    expect(after.workbook.document().results.pivots["pivot-1"].result.includedRecordCount).toBe(0);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(onError).not.toHaveBeenCalled();
  } finally {view.unmount(); session.dispose();}
});
