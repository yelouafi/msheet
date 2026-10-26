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

// While the reference picks from the grid the manager is a strip: the picker owns Escape, Tab is not held, and the
// dialog (with its draft and focus-return target) is the same one afterwards.
const nextFrame = () => act(() => new Promise<void>(done => requestAnimationFrame(() => done())));
it("cancels only the pick on Escape while picking, then closes on the next Escape", async () => {
  const {session, view, onClose, returnFocusToGrid} = await fixture();
  await nextFrame();
  const dialog = view.getByRole("dialog", {name: "Named range manager"});
  const reference = () => (view.getByTestId("named-range-reference") as HTMLInputElement).value;
  expect(reference()).toBe("='Sheet1'!$A$1:$B$1");
  fireEvent.click(view.getByTestId("named-range-reference-pick"));
  act(() => {session.goTo("C3:D4");});
  await waitFor(() => expect(reference()).toBe("='Sheet1'!$C$3:$D$4"));
  fireEvent.keyDown(view.getByTestId("named-range-reference"), {key: "Escape"});
  expect(view.getByRole("dialog", {name: "Named range manager"})).toBe(dialog);
  expect(dialog.hasAttribute("data-picking")).toBe(false);
  expect(reference()).toBe("='Sheet1'!$A$1:$B$1");
  expect(onClose).not.toHaveBeenCalled();
  fireEvent.keyDown(view.getByTestId("named-range-name"), {key: "Escape"});
  expect(onClose).toHaveBeenCalledTimes(1);
  await nextFrame();
  expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
  view.unmount(); session.dispose();
});

it("leaves Tab to the page while picking and keeps the draft and the dialog across the pick", async () => {
  const {session, view, onClose, returnFocusToGrid} = await fixture();
  await nextFrame();
  const dialog = view.getByRole("dialog", {name: "Named range manager"});
  fireEvent.change(view.getByTestId("named-range-name"), {target: {value: "Amount"}});
  fireEvent.change(view.getByTestId("named-range-comment"), {target: {value: "Draft note"}});
  fireEvent.click(view.getByTestId("named-range-reference-pick"));
  const done = view.getByTestId("named-range-reference-done");
  done.focus();
  expect(fireEvent.keyDown(done, {key: "Tab"})).toBe(true);
  expect(document.activeElement).toBe(done);
  act(() => {session.goTo("B2");});
  fireEvent.click(done);
  expect(view.getByRole("dialog", {name: "Named range manager"})).toBe(dialog);
  expect((view.getByTestId("named-range-name") as HTMLInputElement).value).toBe("Amount");
  expect((view.getByTestId("named-range-comment") as HTMLTextAreaElement).value).toBe("Draft note");
  expect((view.getByTestId("named-range-reference") as HTMLInputElement).value).toBe("='Sheet1'!$B$2");
  const save = view.getByTestId("named-range-save");
  save.focus();
  expect(fireEvent.keyDown(save, {key: "Tab"})).toBe(false);
  fireEvent.mouseDown(dialog.parentElement!);
  expect(view.getByRole("dialog", {name: "Named range manager"})).toBe(dialog);
  fireEvent.click(view.getByRole("button", {name: "Close"}));
  expect(onClose).toHaveBeenCalledTimes(1);
  await nextFrame();
  expect(returnFocusToGrid).toHaveBeenCalledTimes(1);
  view.unmount(); session.dispose();
});

it("picks Refers to on another sheet with the sheet prefix: Escape cancels, Enter commits, the dialog stays open", async () => {
  const {session, view, onClose} = await fixture();
  await act(async () => {await session.createSheet("Data 2");});
  const prior = {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]};
  act(() => {session.select("sheet-1", prior);});
  await nextFrame();
  const dialog = view.getByRole("dialog", {name: "Named range manager"});
  const reference = () => view.getByTestId("named-range-reference") as HTMLInputElement, before = reference().value;
  const pickC3 = () => act(() => {session.select("sheet-2", {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 3, col: 3}}]});});
  fireEvent.click(view.getByTestId("named-range-reference-pick"));
  pickC3();
  expect(reference().value).toBe("='Data 2'!$C$3:$D$4");
  fireEvent.keyDown(document.body, {key: "Escape"});
  expect(reference().value).toBe(before);
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  fireEvent.click(view.getByTestId("named-range-reference-pick"));
  pickC3();
  // An IME composing Enter is not a commit.
  fireEvent.keyDown(document.body, {key: "Enter", keyCode: 229});
  expect(reference().getAttribute("data-picking")).toBe("true");
  fireEvent.keyDown(document.body, {key: "Enter"});
  expect(reference()).toMatchObject({value: "='Data 2'!$C$3:$D$4"});
  expect(reference().getAttribute("data-picking")).toBe("false");
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: prior, referencePick: null});
  expect(view.getByRole("dialog", {name: "Named range manager"})).toBe(dialog);
  expect(onClose).not.toHaveBeenCalled();
  view.unmount(); session.dispose();
});
