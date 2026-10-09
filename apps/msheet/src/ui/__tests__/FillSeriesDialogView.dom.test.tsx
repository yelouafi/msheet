// @vitest-environment jsdom
import {act, cleanup, fireEvent, render} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {afterEach, expect, it, vi} from "vitest";
import {FillSeriesDialogView} from "../FillSeriesDialogView";
afterEach(cleanup);
const viewModel = {defaultDirection: "down" as const, defaultSeriesType: "number" as const, step: 1,
  directionOptions: [{direction: "down" as const, enabled: true}], rangeLabel: "A1:A4", enabled: true};
it("keeps Tab and Shift+Tab inside the modal controls", async () => {
  const user = userEvent.setup();
  const view = render(<><button>Outside</button><FillSeriesDialogView viewModel={viewModel} onClose={() => {}} onSubmit={() => true} /></>);
  const first = view.getByTestId("fill-series-direction"), last = view.getByRole("button", {name: "Fill"});
  first.focus(); await user.tab({shift: true}); expect(document.activeElement).toBe(last);
  await user.tab(); expect(document.activeElement).toBe(first);
  view.getByRole("button", {name: "Outside"}).focus(); await user.tab(); expect(document.activeElement).toBe(first);
});
// lint-tests-disable spy-only: onClose being invoked exactly once is the contract
it("does not close twice when a submitted fill finishes after Escape", async () => {
  let finish!: (handled: boolean) => void;
  const pending = new Promise<boolean>(resolve => {finish = resolve;});
  const onClose = vi.fn(), onSubmit = vi.fn(() => pending);
  const view = render(<FillSeriesDialogView viewModel={viewModel} onClose={onClose} onSubmit={onSubmit} />);
  fireEvent.submit(view.getByRole("dialog"));
  fireEvent.keyDown(document, {key: "Escape"});
  expect(onClose).toHaveBeenCalledTimes(1);
  await act(async () => {finish(true); await pending;});
  expect(onClose).toHaveBeenCalledTimes(1);
  fireEvent.submit(view.getByRole("dialog")); expect(onSubmit).toHaveBeenCalledTimes(1);
});
// lint-tests-disable spy-only: onClose must not be called after the host unmounts the dialog
it("does not invoke a stale close handler after the host unmounts a pending dialog", async () => {
  let finish!: (handled: boolean) => void;
  const pending = new Promise<boolean>(resolve => {finish = resolve;});
  const onClose = vi.fn();
  const view = render(<FillSeriesDialogView viewModel={viewModel} onClose={onClose} onSubmit={() => pending} />);
  fireEvent.submit(view.getByRole("dialog")); view.unmount();
  await act(async () => {finish(true); await pending;});
  expect(onClose).not.toHaveBeenCalled();
});
