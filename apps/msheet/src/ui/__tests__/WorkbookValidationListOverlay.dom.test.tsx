// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement validation choices must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {WorkbookValidationControlOverlay} from "../WorkbookValidationControlOverlay";
afterEach(cleanup);
async function fixture() {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: true,
    invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["Red", "Blue"]}}}});
  const model = createWorkbookGridFrame(session.snapshot(), {width: 600, height: 300, scrollLeft: 0, scrollTop: 0}).validationControl;
  return {session, model};
}
it("navigates choices with the keyboard and dispatches the selected command", async () => {
  const {session, model} = await fixture(), focus = vi.fn();
  const view = render(<WorkbookValidationControlOverlay model={model} dispatchCommand={command => session.execute(command)} onError={vi.fn()} returnFocusToGrid={focus} />);
  fireEvent.keyDown(view.getByTestId("workbook-validation-dropdown"), {key: "ArrowDown"});
  expect(document.activeElement?.textContent).toBe("Red");
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(view.queryByRole("menu")).toBeNull(); expect(document.activeElement).toBe(view.getByTestId("workbook-validation-dropdown"));
  fireEvent.keyDown(document.activeElement!, {key: "ArrowDown"});
  fireEvent.keyDown(document.activeElement!, {key: "End"}); expect(document.activeElement?.textContent).toBe("Blue");
  fireEvent.click(document.activeElement!);
  await waitFor(() => expect(view.queryByRole("menu")).toBeNull());
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Blue");
  expect(focus).toHaveBeenCalledTimes(1);
  session.dispose();
});
it("keeps rejected choices open, blocks duplicate submissions and ignores stale completion", async () => {
  const {session, model} = await fixture(), focus = vi.fn(); let settle!: (result: {status: string; message?: string}) => void;
  const dispatch = vi.fn(() => new Promise<{status: string; message?: string}>(done => {settle = done;}));
  const view = render(<WorkbookValidationControlOverlay model={model} dispatchCommand={dispatch} onError={vi.fn()} returnFocusToGrid={focus} />);
  fireEvent.click(view.getByTestId("workbook-validation-dropdown"));
  fireEvent.click(view.getByRole("menuitemradio", {name: "Red"})); fireEvent.click(view.getByRole("menuitemradio", {name: "Blue"}));
  expect(dispatch).toHaveBeenCalledTimes(1);
  await act(async () => {settle({status: "rejected", message: "Changed source"});});
  expect(document.activeElement?.textContent).toBe("Red");
  expect(view.getByRole("alert").textContent).toBe("Changed source"); expect(view.getByRole("menu")).toBeTruthy();
  fireEvent.click(view.getByRole("menuitemradio", {name: "Blue"}));
  view.rerender(<WorkbookValidationControlOverlay model={null} dispatchCommand={dispatch} onError={vi.fn()} returnFocusToGrid={focus} />);
  await act(async () => {settle({status: "committed"});});
  expect(focus).not.toHaveBeenCalled(); session.dispose();
});

it("renders non-list help without a dropdown and removes it when the target disappears", async () => {
  const {session} = await fixture();
  await session.execute({kind: "dataValidation.apply", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    allowBlank: true, invalidBehavior: "reject", condition: {kind: "boolean"}, inputMessage: {title: "Confirmation", message: "Use TRUE or FALSE"}}});
  const model = createWorkbookGridFrame(session.snapshot(), {width: 600, height: 300, scrollLeft: 0, scrollTop: 0}).validationControl;
  const props = {dispatchCommand: vi.fn(), onError: vi.fn(), returnFocusToGrid: vi.fn()};
  const view = render(<WorkbookValidationControlOverlay model={model} {...props} />);
  expect(view.getByRole("note").textContent).toBe("ConfirmationUse TRUE or FALSE");
  expect(view.queryByTestId("workbook-validation-dropdown")).toBeNull();
  view.rerender(<WorkbookValidationControlOverlay model={null} {...props} />);
  expect(view.queryByRole("note")).toBeNull(); expect(props.dispatchCommand).not.toHaveBeenCalled();
  session.dispose();
});
