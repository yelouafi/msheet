// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {StrictMode} from "react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement validation must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {WorkbookDataValidationDialog} from "../WorkbookDataValidationDialog";
afterEach(cleanup);
it("creates, reopens and clears real rules with exact undo and rejected writes", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), close = vi.fn(), focus = vi.fn();
  const props = {session, onClose: close, returnFocusToGrid: focus};
  const view = render(<StrictMode><WorkbookDataValidationDialog {...props} /></StrictMode>);
  const values = await view.findByTestId("data-validation-values-input");
  fireEvent.change(values, {target: {value: "Red\nBlue"}});
  fireEvent.click(view.getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(1));
  expect(session.snapshot().workbook.dataValidation("sheet-1", {row: 0, col: 0})?.list).toEqual({values: ["Red", "Blue"]});
  expect(focus).toHaveBeenCalledTimes(1);
  await act(async () => {expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Wrong"}]})).status).toBe("rejected");});
  view.unmount();
  const before = session.snapshot().workbook.document();
  const reopened = render(<WorkbookDataValidationDialog {...props} />);
  expect((await reopened.findByTestId("data-validation-values-input") as HTMLTextAreaElement).value).toBe("Red\nBlue");
  fireEvent.click(reopened.getByRole("button", {name: "Clear validation"}));
  await waitFor(() => expect(close).toHaveBeenCalledTimes(2));
  expect(session.snapshot().workbook.sheet("sheet-1").dataValidationRules).toHaveLength(0);
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
  reopened.unmount(); session.dispose();
});
