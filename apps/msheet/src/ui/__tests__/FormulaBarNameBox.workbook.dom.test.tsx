// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, waitFor, within } from "@testing-library/react";
import { afterEach, expect, it, vi } from "vitest";
import { createWorkbookSession, getWorkbookNameBoxReadModel, type WorkbookNameBoxCommitResult } from "@msheet/session";
import { FormulaBarNameBox } from "../formula-bar-name-box";
afterEach(cleanup);
it("returns focus after Enter and Escape but keeps rejected submissions and ordinary blur in their owner", async () => {
  const commit = vi.fn(async (value: string): Promise<WorkbookNameBoxCommitResult> => value === "bad"
    ? {ok: false, code: "invalidReference"} : {ok: true, mode: "goTo"});
  const restore = vi.fn(() => within(container).getByRole("button").focus());
  const {container} = render(<><FormulaBarNameBox commitNameBoxValue={commit} isEditing={false} nameBoxDisplay="A1"
    returnFocusToGrid={restore} /><button>Grid</button></>);
  const input = within(container).getByRole("textbox") as HTMLInputElement;
  act(() => input.focus()); fireEvent.change(input, {target: {value: "B2"}}); fireEvent.keyDown(input, {key: "Enter"});
  await waitFor(() => expect(document.activeElement).toBe(within(container).getByRole("button")));
  expect(restore).toHaveBeenCalledTimes(1); expect(commit).toHaveBeenCalledTimes(1);
  act(() => input.focus()); fireEvent.change(input, {target: {value: "bad"}}); fireEvent.keyDown(input, {key: "Enter"});
  await waitFor(() => expect(input.getAttribute("aria-invalid")).toBe("true"));
  expect(document.activeElement).toBe(input); expect(restore).toHaveBeenCalledTimes(1);
  fireEvent.keyDown(input, {key: "Escape"}); expect(document.activeElement).toBe(within(container).getByRole("button"));
  expect(restore).toHaveBeenCalledTimes(2); expect(commit).toHaveBeenCalledTimes(2);
  act(() => input.focus()); fireEvent.change(input, {target: {value: "C3"}});
  act(() => within(container).getByRole("button").focus());
  await waitFor(() => expect(commit).toHaveBeenCalledTimes(3)); expect(restore).toHaveBeenCalledTimes(2);
});
it("defines a name with the replacement session and submits only once across Enter and blur", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const commit = vi.fn((value: string) => session.commitNameBoxValue(value));
  const {container} = render(<FormulaBarNameBox commitNameBoxValue={commit} isEditing={false} nameBoxDisplay={getWorkbookNameBoxReadModel(session.snapshot()).label} />);
  const input = within(container).getByRole("textbox") as HTMLInputElement;
  act(() => input.focus()); fireEvent.change(input, {target: {value: "Sales"}});
  fireEvent.keyDown(input, {key: "Enter"}); fireEvent.keyDown(input, {key: "Enter"});
  await waitFor(() => expect(document.activeElement).not.toBe(input));
  expect(commit).toHaveBeenCalledTimes(1); expect(Object.values(session.snapshot().workbook.namedRanges).map(name => name.name)).toEqual(["Sales"]);
  expect(session.snapshot().history.undoDepth).toBe(1); session.dispose();
});
it("preserves a newer draft when an older submission rejects and Escape does not submit on blur", async () => {
  let settle!: (value: WorkbookNameBoxCommitResult) => void;
  const promise = new Promise<WorkbookNameBoxCommitResult>(resolve => {settle = resolve;}), commit = vi.fn(() => promise);
  const {container} = render(<FormulaBarNameBox commitNameBoxValue={commit} isEditing={false} nameBoxDisplay="A1" />);
  const input = within(container).getByRole("textbox") as HTMLInputElement;
  act(() => input.focus()); fireEvent.change(input, {target: {value: "old"}}); fireEvent.keyDown(input, {key: "Enter"});
  fireEvent.change(input, {target: {value: "new draft"}});
  await act(async () => {settle({ok: false, code: "nameAlreadyExists"}); await promise;});
  expect(input.value).toBe("new draft"); expect(input.getAttribute("aria-invalid")).toBeNull();
  fireEvent.keyDown(input, {key: "Escape"}); expect(commit).toHaveBeenCalledTimes(1); expect(input.value).toBe("A1");
});
it("reports a rejected Enter draft and resets rejected blur to the latest displayed selection", async () => {
  const commit = vi.fn(async (): Promise<WorkbookNameBoxCommitResult> => ({ok: false, code: "invalidReference"}));
  const {container, rerender} = render(<FormulaBarNameBox commitNameBoxValue={commit} isEditing={false} nameBoxDisplay="A1" />);
  const input = within(container).getByRole("textbox") as HTMLInputElement;
  act(() => input.focus()); fireEvent.change(input, {target: {value: "bad name"}}); fireEvent.keyDown(input, {key: "Enter"});
  await waitFor(() => expect(input.getAttribute("aria-invalid")).toBe("true"));
  rerender(<FormulaBarNameBox commitNameBoxValue={commit} isEditing={false} nameBoxDisplay="D4" />);
  act(() => input.blur()); await waitFor(() => expect(input.value).toBe("D4")); expect(input.getAttribute("aria-invalid")).toBeNull();
});
