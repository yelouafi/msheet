// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {WorkbookSaveCopyButton} from "../WorkbookSaveCopyButton";
afterEach(cleanup);
it("prevents duplicate downloads and permits retry after failure", async () => {
  let reject!: (error: Error) => void;
  const save = vi.fn(() => new Promise<void>((_, fail) => {reject = fail;}));
  const view = render(<WorkbookSaveCopyButton saveCopy={save} displayLanguage="en" />);
  const button = view.getByRole("button", {name: "Save a Copy"}); fireEvent.click(button); fireEvent.click(button); expect(save).toHaveBeenCalledTimes(1);
  await act(async () => {reject(new Error("blocked"));}); await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  save.mockImplementation(async () => {}); fireEvent.click(button); await waitFor(() => expect((button as HTMLButtonElement).disabled).toBe(false));
  expect(view.queryByRole("alert")).toBeNull(); expect(save).toHaveBeenCalledTimes(2);
});
