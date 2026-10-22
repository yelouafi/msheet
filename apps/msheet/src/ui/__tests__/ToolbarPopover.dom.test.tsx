// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {ToolbarPopover} from "../ToolbarPopover";
import {ToolbarAdaptiveGroup, WorkbookToolbar} from "../WorkbookToolbar";

afterEach(() => {cleanup(); vi.unstubAllGlobals();});
const nextFrame = () => act(async () => {await new Promise(resolve => requestAnimationFrame(resolve));});

function Host({onReturnFocus, inOverflow = false}: {onReturnFocus?: () => void; inOverflow?: boolean}) {
  const popover = <ToolbarPopover testId="options" label="Options" dialogLabel="Cell options" onReturnFocus={onReturnFocus}>
    <label><input type="checkbox" />Wrap</label><button type="button">Apply</button>
  </ToolbarPopover>;
  // In the overflow: the popover's group collapsed at a narrow toolbar width.
  return <><WorkbookToolbar label="Tools" moreLabel="More tools" testId="tools"
    primary={<><button type="button">Bold</button>{inOverflow ? <ToolbarAdaptiveGroup>{popover}</ToolbarAdaptiveGroup> : popover}<button type="button">Italic</button></>} />
    <button type="button">Sheet</button></>;
}

it("opens a named dialog that takes focus, and keeps arrow keys from the toolbar's roving focus", async () => {
  const view = render(<Host />), trigger = view.getByTestId("options-trigger");
  expect(view.queryByRole("dialog")).toBeNull();
  act(() => trigger.focus()); fireEvent.click(trigger);
  const dialog = view.getByRole("dialog", {name: "Cell options"});
  expect(trigger.getAttribute("aria-expanded")).toBe("true");
  await nextFrame();
  const checkbox = within(dialog).getByRole("checkbox", {name: "Wrap"}), apply = within(dialog).getByRole("button", {name: "Apply"});
  expect(document.activeElement).toBe(checkbox);
  fireEvent.keyDown(checkbox, {key: "ArrowRight"});
  expect(document.activeElement).toBe(checkbox);
  act(() => apply.focus()); fireEvent.keyDown(apply, {key: "End"});
  expect(document.activeElement).toBe(apply);
  // From the trigger, roving focus still moves across the toolbar, skipping the popover's controls.
  act(() => trigger.focus()); fireEvent.keyDown(trigger, {key: "ArrowRight"});
  expect(document.activeElement).toBe(view.getByRole("button", {name: "Italic"}));
});

it("skips a closed popover's controls in roving focus and returns focus to the trigger on Escape", async () => {
  const view = render(<Host />), trigger = view.getByTestId("options-trigger"), bold = view.getByRole("button", {name: "Bold"});
  act(() => bold.focus()); fireEvent.keyDown(bold, {key: "ArrowRight"});
  expect(document.activeElement).toBe(trigger);
  fireEvent.keyDown(trigger, {key: "ArrowRight"});
  expect(document.activeElement).toBe(view.getByRole("button", {name: "Italic"}));
  fireEvent.click(trigger); await nextFrame();
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(trigger.getAttribute("aria-expanded")).toBe("false");
  expect(view.queryByRole("dialog")).toBeNull();
  await nextFrame();
  expect(document.activeElement).toBe(trigger);
});

it("returns focus to the host's target on Escape when it differs from the trigger", async () => {
  let sheet: HTMLElement | null = null;
  const view = render(<Host onReturnFocus={() => sheet?.focus()} />);
  sheet = view.getByRole("button", {name: "Sheet"});
  fireEvent.click(view.getByTestId("options-trigger")); await nextFrame();
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await nextFrame();
  expect(document.activeElement).toBe(sheet);
});

it("in the toolbar overflow, Escape closes only the popover and an outside press closes it", async () => {
  // Without layout measurement, a narrow viewport starts the toolbar compact.
  vi.stubGlobal("ResizeObserver", undefined);
  vi.stubGlobal("matchMedia", (query: string) => ({matches: query === "(max-width: 1100px)", media: query, addEventListener() {}, removeEventListener() {}}));
  const view = render(<Host inOverflow />), more = view.getByTestId("tools-more");
  expect(view.getByTestId("tools").getAttribute("data-layout-mode")).toBe("compact");
  fireEvent.click(more);
  const trigger = view.getByTestId("options-trigger");
  fireEvent.click(trigger); await nextFrame();
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(trigger.getAttribute("aria-expanded")).toBe("false");
  expect(more.getAttribute("aria-expanded")).toBe("true");
  fireEvent.click(trigger);
  fireEvent.pointerDown(view.getByRole("dialog", {name: "Cell options"}));
  expect(trigger.getAttribute("aria-expanded")).toBe("true");
  fireEvent.pointerDown(view.getByRole("button", {name: "Bold"}));
  expect(trigger.getAttribute("aria-expanded")).toBe("false");
  expect(more.getAttribute("aria-expanded")).toBe("true");
});
