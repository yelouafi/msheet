// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {StrictMode, startTransition, useState} from "react";
import {createRoot} from "react-dom/client";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Shared validation dialog must not load the legacy store.");});
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {DataValidationDialogView, type DataValidationDialogViewProps} from "../DataValidationDialogView";
const sessions: WorkbookSession[] = [];
afterEach(() => {cleanup(); for (const session of sessions.splice(0)) session.dispose();});
const makeSession = () => {const session = createWorkbookSession({rows: 20, cols: 10}, () => {}); sessions.push(session); return session;};
const makeProps = (picker: WorkbookSession = makeSession()): DataValidationDialogViewProps => ({displayLanguage: "en", onClose: vi.fn(), returnFocusToGrid: vi.fn(), picker,
  viewModel: {activeCell: {row: 0, col: 0}, activeSheetId: "sheet-1", activeRule: null, rules: [], selectionRangeText: "A1", selectionRanges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], sourceSheets: [{id: "sheet-1", name: "Sheet1"}], namedRangeNames: []},
  actions: {dispatchCommand: vi.fn(() => ({ok: true as const, changed: true})), parseRangeText: () => null},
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
    // ModalDialog returns focus on the frame after closing.
    await act(() => new Promise(done => requestAnimationFrame(() => done(undefined))));
    expect(props.onClose).toHaveBeenCalledTimes(calls); expect(props.returnFocusToGrid).toHaveBeenCalledTimes(calls);
    view.unmount();
  }
});
// The app mounts under StrictMode, whose development double-invocation re-runs mount effects (layout ones included)
// when the deferred passive effects flush, which an early Cancel precedes: a mount-time focus then lands after the
// grid's and is stranded on <body> when the dialog unmounts.
it.each([["plain", false], ["StrictMode", true]] as const)("keeps grid focus when cancelled before a deferred %s mount's passive effects run", async (_name, strict) => {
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
    startTransition(() => root.render(strict ? <StrictMode><Host /></StrictMode> : <Host />));
    await cancelled;
    // Focus returns on the frame after closing; wait past it so a later focus would show.
    await new Promise(done => setTimeout(done, 60));
    expect(container.querySelector('[role="dialog"]')).toBeNull();
    expect(document.activeElement).toBe(grid);
  } finally {
    root.unmount(); grid.remove(); container.remove();
    (globalThis as {IS_REACT_ACT_ENVIRONMENT?: boolean}).IS_REACT_ACT_ENVIRONMENT = previousActEnvironment;
  }
});

// Picking a source range collapses the dialog to a strip without unmounting it (docs/ui-shell.md, "Which surface").
const nextFrame = () => act(() => new Promise<void>(done => requestAnimationFrame(() => done())));
const pickC3D4 = (session: WorkbookSession) => act(() => session.select("sheet-1", {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 3, col: 3}}]}));
async function startSourcePick(view: ReturnType<typeof render>) {
  await nextFrame();
  fireEvent.change(view.getByTestId("data-validation-source-kind"), {target: {value: "range"}});
  fireEvent.change(view.getByTestId("data-validation-source-range"), {target: {value: "B1:B4"}});
  fireEvent.click(view.getByTestId("data-validation-source-range-pick"));
  return view.getByRole("dialog", {name: "Data validation"});
}
it("cancels only the pick on Escape while picking, then closes on the next Escape", async () => {
  const props = makeProps(), view = render(<DataValidationDialogView {...props} />);
  const dialog = await startSourcePick(view);
  expect(dialog.getAttribute("data-collapsed")).toBe("true");
  pickC3D4(props.picker as WorkbookSession);
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("C3:D4");
  fireEvent.keyDown(view.getByTestId("data-validation-source-range"), {key: "Escape"});
  // Escape cancels the pick and restores the selection captured when it began.
  expect((props.picker as WorkbookSession).snapshot()).toMatchObject({referencePick: null, selection: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]}});
  expect(view.getByRole("dialog", {name: "Data validation"})).toBe(dialog);
  expect(dialog.hasAttribute("data-collapsed")).toBe(false);
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("B1:B4");
  expect(props.onClose).not.toHaveBeenCalled();
  fireEvent.keyDown(view.getByTestId("data-validation-source-range"), {key: "Escape"});
  expect(props.onClose).toHaveBeenCalledTimes(1);
});
it("leaves Tab to the page while picking and contains it again afterwards", async () => {
  const props = makeProps(), view = render(<DataValidationDialogView {...props} />);
  await startSourcePick(view);
  const done = view.getByTestId("data-validation-source-range-done");
  done.focus();
  expect(fireEvent.keyDown(done, {key: "Tab"})).toBe(true);
  expect(document.activeElement).toBe(done);
  fireEvent.click(done);
  const apply = view.getByRole("button", {name: "Apply"});
  apply.focus();
  expect(fireEvent.keyDown(apply, {key: "Tab"})).toBe(false);
  expect(document.activeElement).toBe(view.getByTestId("data-validation-source-kind"));
});
it("keeps the dialog, its draft and its focus-return target across a pick", async () => {
  const props = makeProps(), view = render(<DataValidationDialogView {...props} />);
  await nextFrame();
  fireEvent.change(view.getByTestId("data-validation-input-message"), {target: {value: "Pick a colour"}});
  const dialog = await startSourcePick(view);
  pickC3D4(props.picker as WorkbookSession);
  fireEvent.click(view.getByTestId("data-validation-source-range-done"));
  expect(view.getByRole("dialog", {name: "Data validation"})).toBe(dialog);
  expect((view.getByTestId("data-validation-input-message") as HTMLInputElement).value).toBe("Pick a colour");
  expect((view.getByTestId("data-validation-source-range") as HTMLInputElement).value).toBe("C3:D4");
  fireEvent.click(view.getByRole("button", {name: "Cancel"}));
  await nextFrame();
  expect(props.onClose).toHaveBeenCalledTimes(1);
  expect(props.returnFocusToGrid).toHaveBeenCalledTimes(1);
});
it("stays open on a backdrop press", async () => {
  const props = makeProps(), view = render(<DataValidationDialogView {...props} />);
  await nextFrame();
  const dialog = view.getByRole("dialog", {name: "Data validation"});
  fireEvent.mouseDown(dialog.parentElement!);
  expect(view.getByRole("dialog", {name: "Data validation"})).toBe(dialog);
  expect(props.onClose).not.toHaveBeenCalled();
});
