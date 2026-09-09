// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookSheetViewControls} from "../WorkbookSheetViewControls";
afterEach(cleanup);
it("freezes at the active cell, unfreezes, and restores panes through undo", async () => {
  const session = createWorkbookSession({}, () => {}); session.goTo("C3");
  const view = render(<WorkbookSheetViewControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  const freeze = view.getByRole("combobox", {name: "Freeze panes"});
  fireEvent.change(freeze, {target: {value: "freeze-panes"}});
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows: 2, frozenColumns: 2}));
  await waitFor(() => expect((freeze as HTMLSelectElement).disabled).toBe(false));
  fireEvent.change(freeze, {target: {value: "unfreeze"}});
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows: 0, frozenColumns: 0}));
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows: 2, frozenColumns: 2});
  view.unmount(); session.dispose();
});
it("toggles sheet-local gridlines and disables view changes while editing", async () => {
  const session = createWorkbookSession({}, () => {}); await session.createSheet("Other");
  const view = render(<WorkbookSheetViewControls session={session} displayLanguage="en" onOutcome={() => {}} onError={() => {}} returnFocusToGrid={() => {}} />);
  fireEvent.click(view.getByRole("checkbox", {name: "Gridlines"}));
  await waitFor(() => expect(session.snapshot().workbook.sheet("sheet-2").showGridlines).toBe(false));
  expect(session.snapshot().workbook.sheet("sheet-1").showGridlines).toBe(true);
  act(() => session.activateSheet("sheet-1")); expect((view.getByRole("checkbox") as HTMLInputElement).checked).toBe(true);
  act(() => session.beginEdit()); expect((view.getByRole("checkbox") as HTMLInputElement).disabled).toBe(true);
  expect((view.getByRole("combobox") as HTMLSelectElement).disabled).toBe(true);
  view.unmount(); session.dispose();
});
