// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {WorkbookNamedRangeManagerDialog} from "../WorkbookNamedRangeManagerDialog";
afterEach(cleanup);
const key = getNamedRangeStorageKey;
async function fixture(language: "en" | "fr" = "en") {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.pasteText("4\t=A1*2");
  const props = {session, displayLanguage: language, onClose: vi.fn(), returnFocusToGrid: vi.fn()};
  return {...props, view: render(<WorkbookNamedRangeManagerDialog {...props} />)};
}

it("creates, renames and deletes through the replacement session", async () => {
  const {session, view} = await fixture();
  fireEvent.change(view.getByTestId("named-range-name"), {target: {value: "Amount"}});
  fireEvent.click(view.getByTestId("named-range-save"));
  await waitFor(() => expect(view.getAllByTestId("named-range-row")).toHaveLength(1));
  await waitFor(() => expect(view.getByTestId("named-range-save").closest("fieldset")?.disabled).toBe(false));
  fireEvent.change(view.getByTestId("named-range-name"), {target: {value: "Price"}});
  fireEvent.change(view.getByTestId("named-range-comment"), {target: {value: "Updated"}});
  fireEvent.click(view.getByTestId("named-range-save"));
  await waitFor(() => expect(session.snapshot().workbook.namedRanges[key("Price")]?.comment).toBe("Updated"));
  await waitFor(() => expect(view.getByTestId("named-range-save").closest("fieldset")?.disabled).toBe(false));
  fireEvent.click(view.getByRole("button", {name: /^Delete$/}));
  await waitFor(() => expect(session.snapshot().workbook.namedRanges[key("Price")]).toBeUndefined());
  view.unmount(); session.dispose();
});

it("rejects an outdated open draft without overwriting a newer definition", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Amount", scope: {kind: "workbook"}, reference: "A1"});
  const view = render(<WorkbookNamedRangeManagerDialog session={session} displayLanguage="en" onClose={vi.fn()} returnFocusToGrid={vi.fn()} />);
  fireEvent.change(view.getByTestId("named-range-comment"), {target: {value: "My draft"}});
  await act(async () => {await session.execute({kind: "name.setComment", name: "Amount", comment: "Newer change"});});
  fireEvent.click(view.getByTestId("named-range-save"));
  await waitFor(() => expect(view.getByRole("alert").textContent).toContain("workbook changed"));
  expect(session.snapshot().workbook.namedRanges[key("Amount")].comment).toBe("Newer change");
  view.unmount(); session.dispose();
});

it("picks a range, restores selection and presents French labels", async () => {
  const {session, view, onClose, returnFocusToGrid} = await fixture("fr");
  const initial = session.snapshot().selection;
  fireEvent.click(view.getByTestId("named-range-reference-pick"));
  act(() => {session.goTo("C3:D4");});
  await waitFor(() => expect((view.getByTestId("named-range-reference") as HTMLInputElement).value).toBe("='Sheet1'!$C$3:$D$4"));
  fireEvent.click(view.getByTestId("named-range-reference-pick"));
  expect(session.snapshot().selection).toEqual(initial);
  expect(view.getByRole("dialog").getAttribute("aria-label")).toBeTruthy();
  fireEvent.keyDown(document, {key: "Escape"});
  expect(onClose).toHaveBeenCalledOnce();
  await waitFor(() => expect(returnFocusToGrid).toHaveBeenCalledOnce());
  view.unmount(); session.dispose();
});

it("can edit the remaining name after deleting a selected name", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  for (const name of ["First", "Second"]) await session.dispatchNamedRangeCommand({kind: "createNamedRange", name, scope: {kind: "workbook"}, reference: "A1"});
  const view = render(<WorkbookNamedRangeManagerDialog session={session} displayLanguage="en" onClose={vi.fn()} returnFocusToGrid={vi.fn()} />);
  fireEvent.click(view.getByRole("button", {name: /^Delete$/}));
  await waitFor(() => expect((view.getByTestId("named-range-name") as HTMLInputElement).value).toBe("Second"));
  await waitFor(() => expect(view.getByTestId("named-range-save").closest("fieldset")?.disabled).toBe(false));
  fireEvent.change(view.getByTestId("named-range-comment"), {target: {value: "Still editable"}});
  fireEvent.click(view.getByTestId("named-range-save"));
  await waitFor(() => expect(session.snapshot().workbook.namedRanges[key("Second")].comment).toBe("Still editable"));
  expect(view.queryByRole("alert")).toBeNull();
  view.unmount(); session.dispose();
});

it("restores range picking within the fixed grid after deleting the original rows", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.goTo("A10");
  const view = render(<WorkbookNamedRangeManagerDialog session={session} displayLanguage="en" onClose={vi.fn()} returnFocusToGrid={vi.fn()} />);
  fireEvent.click(view.getByTestId("named-range-reference-pick"));
  await act(async () => {await session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 5, count: 5});});
  fireEvent.keyDown(document, {key: "Escape"});
  expect(session.snapshot().selection.activeCell).toEqual({row: 9, col: 0});
  expect(view.getByTestId("named-range-name")).toBeTruthy();
  view.unmount(); session.dispose();
});
