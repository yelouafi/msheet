// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookCellShiftDialog} from "../WorkbookCellShiftDialog";
afterEach(() => {cleanup(); vi.restoreAllMocks();});
const cases = [
  ["insert", "right", 0, 1, "A"], ["insert", "down", 1, 0, "A"],
  ["insert", "entireRow", 2, 1, "D"], ["insert", "entireColumn", 1, 2, "D"],
  ["delete", "left", 0, 0, "B"], ["delete", "up", 0, 0, "C"],
  ["delete", "entireRow", 0, 1, "D"], ["delete", "entireColumn", 1, 0, "D"],
] as const;
it.each(cases)("dispatches %s %s with exact undo and restored focus", async (mode, id, row, col, input) => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("A\tB\nC\tD"); session.selectCell("sheet-1", {row: 0, col: 0});
  const before = session.snapshot().workbook.document(), onClose = vi.fn(), onError = vi.fn(), focus = vi.fn();
  const view = render(<WorkbookCellShiftDialog session={session} mode={mode} displayLanguage="en" onClose={onClose}
    returnFocusToGrid={focus} onError={onError} onOutcome={() => {}} />);
  expect(view.getAllByRole("radio")).toHaveLength(4);
  const radio = view.container.querySelector<HTMLInputElement>(`input[value="${id}"]`)!;
  await waitFor(() => expect(radio.disabled).toBe(false)); fireEvent.click(radio);
  fireEvent.submit(view.getByRole("dialog"));
  await waitFor(() => expect(onClose).toHaveBeenCalledOnce());
  await waitFor(() => expect(focus).toHaveBeenCalledOnce()); expect(onError).not.toHaveBeenCalled();
  expect(session.snapshot().workbook.cell("sheet-1", {row, col})?.input).toBe(input);
  await act(async () => {await session.undo();}); expect(session.snapshot().workbook.document()).toEqual(before);
  view.unmount(); session.dispose();
});
it.each([["insert", "en", "Applies to B2:C3"], ["delete", "fr", "S’applique à B2:C3"]] as const)("names the %s target range under the title (%s)", (mode, language, text) => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.goTo("B2:C3");
  const view = render(<WorkbookCellShiftDialog session={session} mode={mode} displayLanguage={language} onClose={() => {}}
    returnFocusToGrid={() => {}} onError={() => {}} onOutcome={() => {}} />);
  expect(view.getByRole("dialog").getAttribute("aria-describedby")).toBeTruthy();
  expect(document.getElementById(view.getByRole("dialog").getAttribute("aria-describedby")!)!.textContent).toBe(text);
  view.unmount(); session.dispose();
});
