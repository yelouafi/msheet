// @vitest-environment jsdom
import {useSyncExternalStore} from "react";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {WorkbookPivotFieldOverlay} from "../WorkbookPivotFieldOverlay";
afterEach(cleanup);
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 15}, error => {throw error;});
  await session.pasteText("Region\tSales\nEast\t20\nWest\t30");
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  const onError = vi.fn();
  function Host() {const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), frame = createWorkbookGridFrame(snapshot, {width: 900, height: 400, scrollLeft: 0, scrollTop: 0});
    return <WorkbookPivotFieldOverlay models={frame.pivotFields} snapshot={snapshot} session={session} onError={onError} />;}
  const view = render(<Host />), trigger = view.getByTestId("pivot-table-field-header-anchor-0-4");
  return {session, view, trigger, onError};
}
it("contains menu keyboard focus, cancels drafts, and applies member selection only on Apply", async () => {
  const {session, view, trigger, onError} = await fixture(), before = session.snapshot().workbook.document();
  fireEvent.click(trigger);
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("pivot-table-grid-sort-ascending")));
  const cancel = view.getByTestId("pivot-table-grid-filter-cancel"); cancel.focus(); fireEvent.keyDown(cancel, {key: "Tab"});
  expect(document.activeElement).toBe(view.getByTestId("pivot-table-grid-sort-ascending"));
  fireEvent.keyDown(document.activeElement!, {key: "Tab", shiftKey: true}); expect(document.activeElement).toBe(cancel);
  fireEvent.click(view.getByRole("checkbox", {name: "West"}));
  expect(session.snapshot().workbook.document()).toEqual(before);
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await waitFor(() => expect(view.queryByTestId("pivot-table-grid-field-menu")).toBeNull());
  await waitFor(() => expect(document.activeElement).toBe(trigger));
  fireEvent.click(trigger); expect((view.getByRole("checkbox", {name: "West"}) as HTMLInputElement).checked).toBe(true);
  fireEvent.click(view.getByRole("checkbox", {name: "West"})); fireEvent.click(view.getByTestId("pivot-table-grid-filter-apply"));
  await waitFor(() => expect(view.queryByTestId("pivot-table-grid-field-menu")).toBeNull());
  expect(trigger.getAttribute("data-filter-active")).toBe("true");
  expect(session.snapshot().workbook.document().results.pivots["pivot-1"]!.result.rowTree.map(node => node.displayValue)).toEqual(["East"]);
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
  expect(onError).not.toHaveBeenCalled(); view.unmount(); session.dispose();
});
it("authors label filters and drops a menu captured before an unrelated workbook edit", async () => {
  const {session, view, trigger} = await fixture(); fireEvent.click(trigger);
  fireEvent.change(view.getByTestId("pivot-table-grid-label-filter"), {target: {value: "beginsWith"}});
  const dialog = within(view.getByTestId("pivot-table-label-filter-dialog"));
  fireEvent.change(dialog.getByTestId("pivot-table-label-filter-value"), {target: {value: "E"}});
  fireEvent.click(dialog.getByTestId("pivot-table-label-filter-apply"));
  await waitFor(() => expect(view.queryByTestId("pivot-table-label-filter-dialog")).toBeNull());
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.filters).toMatchObject([{kind: "label", fieldId: "region", operator: "beginsWith", value: "E"}]);
  fireEvent.click(trigger);
  await act(async () => {await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "unrelated"}]});});
  expect(view.queryByTestId("pivot-table-grid-field-menu")).toBeNull(); view.unmount(); session.dispose();
});
it("closes only a filter dialog on Escape, returning to the field menu with its draft", async () => {
  const {session, view, trigger, onError} = await fixture(), before = session.snapshot().workbook.document();
  fireEvent.click(trigger);
  const menu = view.getByTestId("pivot-table-grid-field-menu");
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("pivot-table-grid-sort-ascending")));
  expect(menu.getAttribute("role")).toBe("dialog");
  fireEvent.click(view.getByRole("checkbox", {name: "West"}));
  fireEvent.change(view.getByTestId("pivot-table-grid-label-filter"), {target: {value: "beginsWith"}});
  const dialog = view.getByRole("dialog", {name: "Label filter for Region"});
  expect(dialog).toBe(view.getByTestId("pivot-table-label-filter-dialog"));
  expect(menu.hidden).toBe(true);
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("pivot-table-label-filter-value")));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(view.queryByTestId("pivot-table-label-filter-dialog")).toBeNull();
  expect(view.getByTestId("pivot-table-grid-field-menu")).toBe(menu);
  expect(menu.hidden).toBe(false);
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("pivot-table-grid-sort-ascending")));
  expect((view.getByRole("checkbox", {name: "West"}) as HTMLInputElement).checked).toBe(false);
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await waitFor(() => expect(view.queryByTestId("pivot-table-grid-field-menu")).toBeNull());
  await waitFor(() => expect(document.activeElement).toBe(trigger));
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(onError).not.toHaveBeenCalled(); view.unmount(); session.dispose();
});
it("does not close a newly opened menu when an older submission settles", async () => {
  const existing = await fixture(), session = existing.session; existing.view.unmount();
  const snapshot = session.snapshot(), frame = createWorkbookGridFrame(snapshot, {width: 900, height: 400, scrollLeft: 0, scrollTop: 0});
  let release!: (result: Awaited<ReturnType<typeof session.execute>>) => void;
  const host = {...session, execute: vi.fn(() => new Promise<Awaited<ReturnType<typeof session.execute>>>(resolve => {release = resolve;}))};
  const view = render(<WorkbookPivotFieldOverlay models={frame.pivotFields} snapshot={snapshot} session={host} onError={() => {}} />);
  const trigger = view.getByTestId("pivot-table-field-header-anchor-0-4");
  fireEvent.click(trigger); fireEvent.click(view.getByTestId("pivot-table-grid-sort-descending"));
  expect(host.execute).toHaveBeenCalledOnce();
  fireEvent.click(trigger); fireEvent.click(trigger);
  expect(view.getByTestId("pivot-table-grid-field-menu")).toBeTruthy();
  await act(async () => {release({status: "unchanged", snapshot: snapshot.workbook});});
  expect(view.getByTestId("pivot-table-grid-field-menu")).toBeTruthy();
  expect((view.getByTestId("pivot-table-grid-sort-ascending") as HTMLButtonElement).disabled).toBe(false);
  view.unmount(); session.dispose();
});
