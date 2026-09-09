// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {WorkbookFillSeriesDialog} from "../WorkbookFillSeriesDialog";
afterEach(cleanup);
const id = "sheet-1";
async function setup() {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText("1");
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}]});
  const onClose = vi.fn(), onOutcome = vi.fn(), onError = vi.fn();
  const view = render(<WorkbookFillSeriesDialog session={session} onClose={onClose} onOutcome={onOutcome} onError={onError} />);
  return {session, view, onClose, onOutcome, onError};
}
it("submits series drafts once, reports the result and closes after commit", async () => {
  const f = await setup(), step = f.view.getByTestId("fill-series-step");
  expect(document.activeElement).toBe(step);
  expect(f.view.getByTestId("fill-series-selection").textContent).toBe("A1:A4");
  fireEvent.change(step, {target: {value: "2"}});
  fireEvent.change(f.view.getByTestId("fill-series-stop"), {target: {value: "5"}});
  const form = f.view.getByRole("dialog");
  fireEvent.submit(form); fireEvent.submit(form);
  await waitFor(() => expect(f.onClose).toHaveBeenCalledTimes(1));
  expect(f.onOutcome).toHaveBeenCalledTimes(1);
  expect(f.session.snapshot().workbook.cell(id, {row: 2, col: 0})?.value).toEqual({kind: "number", value: 5});
  expect(f.session.snapshot().workbook.cell(id, {row: 3, col: 0})).toBeUndefined();
  expect(f.onError).not.toHaveBeenCalled(); f.session.dispose();
});
it("keeps rejected fills open and displays the workbook rejection", async () => {
  const f = await setup();
  await act(async () => {await f.session.execute({kind: "sheet.protect", sheetId: id,
    definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});});
  const before = f.session.snapshot().workbook;
  fireEvent.submit(f.view.getByRole("dialog"));
  await waitFor(() => expect(f.view.getByRole("alert").textContent).toContain("protection"));
  expect(f.onClose).not.toHaveBeenCalled();
  expect(f.session.snapshot().workbook).toBe(before); f.session.dispose();
});
it("validates drafts without a command and closes on Escape", async () => {
  const f = await setup(), step = f.view.getByTestId("fill-series-step");
  fireEvent.change(step, {target: {value: "0"}}); fireEvent.submit(f.view.getByRole("dialog"));
  expect(step.getAttribute("aria-invalid")).toBe("true");
  expect(f.onOutcome).not.toHaveBeenCalled(); expect(f.onClose).not.toHaveBeenCalled();
  fireEvent.keyDown(document, {key: "Escape"}); expect(f.onClose).toHaveBeenCalledTimes(1);
  f.session.dispose();
});
