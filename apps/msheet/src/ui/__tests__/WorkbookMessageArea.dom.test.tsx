// @vitest-environment jsdom
import {act, cleanup, fireEvent, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {WorkbookMessageArea, type MessageAreaItem} from "../WorkbookMessageArea";
import {MessageBanner} from "../WorkbookMessageBanner";

afterEach(() => {cleanup(); vi.useRealTimers();});
const item = (id: string, tier: MessageAreaItem["tier"], text: string): MessageAreaItem =>
  ({id, tier, render: () => <MessageBanner tone={tier === "info" ? "info" : "warning"} role="status">{text}</MessageBanner>});
const text = (view: ReturnType<typeof render>) => view.getByTestId("workbook-message-text").textContent;

it("times out an information notice after 5 s, keeps a warning, and collapses when empty", () => {
  vi.useFakeTimers();
  const copied = item("copied:1", "info", "Selection copied"), warning = item("file-warnings:1", "warning", "1 compatibility warning");
  const view = render(<WorkbookMessageArea items={[copied]} displayLanguage="en" />);
  expect(text(view)).toBe("Selection copied");
  act(() => {vi.advanceTimersByTime(4_999);});
  expect(text(view)).toBe("Selection copied");
  act(() => {vi.advanceTimersByTime(1);});
  expect(view.queryByTestId("workbook-message-area")).toBeNull();
  view.rerender(<WorkbookMessageArea items={[copied, warning]} displayLanguage="en" />);
  act(() => {vi.advanceTimersByTime(600_000);});
  expect(text(view)).toBe("1 compatibility warning");
  view.rerender(<WorkbookMessageArea items={[copied]} displayLanguage="en" />);
  expect(view.queryByTestId("workbook-message-area")).toBeNull();
});

it("keeps a save failure over a later information notice and offers the queue inside the banner", () => {
  vi.useFakeTimers();
  const failure = item("save-failure", "saveFailure", "Changes could not be saved locally");
  const view = render(<WorkbookMessageArea items={[failure]} displayLanguage="fr" />);
  act(() => {vi.advanceTimersByTime(1_000);});
  view.rerender(<WorkbookMessageArea items={[failure, item("copied:1", "info", "Selection copied")]} displayLanguage="fr" />);
  expect(view.getByTestId("workbook-message-area").dataset.tier).toBe("saveFailure");
  const more = view.getByTestId("workbook-message-area-queued");
  expect(more.textContent).toBe("+1 de plus");
  expect(more.getAttribute("aria-label")).toBe("Afficher le message suivant (1 de plus)");
  expect(view.getByRole("status").contains(more)).toBe(true);
  act(() => {vi.advanceTimersByTime(5_000);});
  expect(text(view)).toBe("Changes could not be saved locally");
  expect(view.queryByTestId("workbook-message-area-queued")).toBeNull();
});

it("pauses the information timeout while the banner is hovered or holds focus", () => {
  vi.useFakeTimers();
  const view = render(<><button type="button">outside</button>
    <WorkbookMessageArea items={[{id: "added:1", tier: "info", render: () =>
      <MessageBanner tone="info" role="status" onDismiss={() => {}} dismissLabel="Dismiss">Worksheet added</MessageBanner>}]} displayLanguage="en" /></>);
  const area = () => view.getByTestId("workbook-message-area");
  act(() => {vi.advanceTimersByTime(3_000);});
  fireEvent.mouseEnter(area());
  act(() => {vi.advanceTimersByTime(60_000);});
  expect(text(view)).toBe("Worksheet added");
  fireEvent.mouseLeave(area());
  act(() => {vi.advanceTimersByTime(1_999);});
  expect(text(view)).toBe("Worksheet added");
  // Focus pauses it too, and leaving the area resumes with the remaining time.
  fireEvent.focusIn(view.getByRole("button", {name: "Dismiss"}));
  act(() => {vi.advanceTimersByTime(60_000);});
  expect(text(view)).toBe("Worksheet added");
  fireEvent.focusOut(view.getByRole("button", {name: "Dismiss"}), {relatedTarget: view.getByRole("button", {name: "outside"})});
  act(() => {vi.advanceTimersByTime(1);});
  expect(view.queryByTestId("workbook-message-area")).toBeNull();
});
