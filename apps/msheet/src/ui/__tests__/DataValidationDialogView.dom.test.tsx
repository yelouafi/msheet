// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {StrictMode, startTransition, useState} from "react";
import {createRoot} from "react-dom/client";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Shared validation dialog must not load the legacy store.");});
import {DataValidationDialogView, type DataValidationDialogViewProps} from "../DataValidationDialogView";
afterEach(cleanup);
const makeProps = (): DataValidationDialogViewProps => ({displayLanguage: "en", onClose: vi.fn(), returnFocusToGrid: vi.fn(),
  viewModel: {activeCell: {row: 0, col: 0}, activeSheetId: "sheet-1", activeRule: null, rules: [], selectionRangeText: "A1", selectionRanges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], sourceSheets: [{id: "sheet-1", name: "Sheet1"}], namedRangeNames: []},
  actions: {dispatchCommand: vi.fn(() => ({ok: true as const, changed: true})), formatFormulaReferenceRanges: () => "A1", isFormulaOperandInput: () => false, parseRangeText: () => null, restoreSelection: vi.fn(), startFormulaReferenceEdit: vi.fn()},
});
it("awaits one submission, retains rejected drafts and closes after a successful retry", async () => {
  const props = makeProps(); let resolve!: (result: {ok: false; code: "writeFailed"}) => void;
  const dispatch = vi.fn().mockImplementationOnce(() => new Promise(done => {resolve = done;})).mockResolvedValue({ok: true, changed: true});
  props.actions.dispatchCommand = dispatch;
  const view = render(<StrictMode><DataValidationDialogView {...props} /></StrictMode>);
  fireEvent.change(view.getByTestId("data-validation-values-input"), {target: {value: "Red\nBlue"}});
  fireEvent.submit(view.getByRole("dialog")); fireEvent.submit(view.getByRole("dialog"));
  expect(dispatch).toHaveBeenCalledTimes(1); expect(view.getByRole("button", {name: "Apply"}).closest("fieldset")?.disabled).toBe(true);
  expect(props.onClose).not.toHaveBeenCalled();
  await act(async () => {resolve({ok: false, code: "writeFailed"});});
  expect(view.getByRole("alert").textContent).toBeTruthy();
  expect((view.getByTestId("data-validation-values-input") as HTMLTextAreaElement).value).toBe("Red\nBlue");
  fireEvent.click(view.getByRole("button", {name: "Apply"}));
  await waitFor(() => expect(props.onClose).toHaveBeenCalledTimes(1));
  expect(props.returnFocusToGrid).toHaveBeenCalledTimes(1);
  expect(dispatch.mock.calls[1][0]).toMatchObject({kind: "applyListRule", source: {values: ["Red", "Blue"]}});
});
it("reports thrown and rejected clear commands and permits retry", async () => {
  const props = makeProps(); props.actions.dispatchCommand = vi.fn().mockImplementationOnce(() => {throw new Error("failed");}).mockRejectedValueOnce(new Error("rejected")).mockResolvedValue({ok: true, changed: false});
  const view = render(<DataValidationDialogView {...props} />);
  for (let attempt = 0; attempt < 2; attempt++) {
    fireEvent.click(view.getByRole("button", {name: "Clear validation"}));
    await waitFor(() => expect(view.getByRole("alert").textContent).toBeTruthy());
    expect(props.onClose).not.toHaveBeenCalled();
  }
  fireEvent.click(view.getByRole("button", {name: "Clear validation"}));
  await waitFor(() => expect(props.onClose).toHaveBeenCalledTimes(1));
});
// lint-tests-disable spy-only: close/focus callbacks firing exactly once (or not at all after unmount) is the contract
it("ignores command settlement after escape or unmount", async () => {
  for (const close of ["escape", "unmount"]) {
    const props = makeProps(); let resolve!: (result: {ok: true; changed: boolean}) => void;
    props.actions.dispatchCommand = vi.fn(() => new Promise<{ok: true; changed: boolean}>(done => {resolve = done;}));
    const view = render(<DataValidationDialogView {...props} />);
    fireEvent.change(view.getByTestId("data-validation-values-input"), {target: {value: "A"}});
    fireEvent.click(view.getByRole("button", {name: "Apply"}));
    if (close === "escape") fireEvent.keyDown(document, {key: "Escape"}); else view.unmount();
    const calls = close === "escape" ? 1 : 0;
    await act(async () => {resolve({ok: true, changed: true});});
    expect(props.onClose).toHaveBeenCalledTimes(calls); expect(props.returnFocusToGrid).toHaveBeenCalledTimes(calls);
    view.unmount();
  }
});
it("keeps grid focus when cancelled before a deferred mount's passive effects run", async () => {
  const previousActEnvironment = (globalThis as {IS_REACT_ACT_ENVIRONMENT?: boolean}).IS_REACT_ACT_ENVIRONMENT;
  (globalThis as {IS_REACT_ACT_ENVIRONMENT?: boolean}).IS_REACT_ACT_ENVIRONMENT = false;
  const grid = document.body.appendChild(document.createElement("div")); grid.tabIndex = 0;
  const container = document.body.appendChild(document.createElement("div")), root = createRoot(container);
  let close!: () => void;
  function Host() {
    const [open, setOpen] = useState(true); close = () => setOpen(false);
    return open ? <DataValidationDialogView {...makeProps()} onClose={() => close()} returnFocusToGrid={() => grid.focus()} /> : null;
  }
  try {
    // A default-priority mount (as from the workbook wrapper's binding effect) commits before its passive effects run.
    const cancelled = new Promise<void>(done => {
      const observer = new MutationObserver(() => {
        const cancel = Array.from(container.querySelectorAll("button")).find(button => button.textContent?.trim() === "Cancel");
        if (!cancel) return;
        observer.disconnect(); cancel.click(); done();
      });
      observer.observe(container, {childList: true, subtree: true});
    });
    startTransition(() => root.render(<Host />));
    await cancelled;
    await new Promise(done => setTimeout(done, 20));
    expect(container.querySelector('[role="dialog"]')).toBeNull();
    expect(document.activeElement).toBe(grid);
  } finally {
    root.unmount(); grid.remove(); container.remove();
    (globalThis as {IS_REACT_ACT_ENVIRONMENT?: boolean}).IS_REACT_ACT_ENVIRONMENT = previousActEnvironment;
  }
});
