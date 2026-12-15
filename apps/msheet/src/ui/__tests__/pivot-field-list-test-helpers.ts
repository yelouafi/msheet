import {fireEvent, within} from "@testing-library/react";
import {vi} from "vitest";

/** Runs an area item's options-menu entry: the item's menu button, then the entry by its accessible name. */
export function runPivotItemMenu(root: HTMLElement, itemName: string, entry: string | RegExp) {
  fireEvent.click(within(root).getByRole("button", {name: `Options for ${itemName}`}));
  const menu = within(document.body).getByRole("menu", {name: `Options for ${itemName}`});
  fireEvent.click(within(menu).getByRole("menuitem", {name: entry}));
}

/** Runs an area item's options-menu entry, finding the item by its id (`workbook-pivot-item-menu-<id>`). */
export function runPivotItemMenuById(root: HTMLElement, itemId: string, entry: string | RegExp) {
  fireEvent.click(within(root).getByTestId(`workbook-pivot-item-menu-${itemId}`));
  fireEvent.click(within(within(document.body).getByRole("menu")).getByRole("menuitem", {name: entry}));
}

/** Opens a value field's settings popover from its item menu. */
export function openPivotValueSettings(root: HTMLElement, label: string) {
  runPivotItemMenu(root, label, "Value field settings…");
  return within(document.body).getByRole("dialog", {name: `Value field settings for ${label}`});
}

/** Shows an item editor (sort and subtotals, grouping) by its section test id, through the item menu entry that opens it. */
export function openPivotItemEditor(root: HTMLElement, testId: string) {
  const shown = within(root).queryByTestId(testId);
  if (shown) return shown;
  for (const button of within(root).queryAllByRole("button", {name: /^Options for /})) {
    fireEvent.click(button);
    const entry = Array.from(document.body.querySelectorAll<HTMLElement>("[role=menu] [data-pivot-opens]"))
      .find(item => item.dataset.pivotOpens!.split(" ").includes(testId));
    if (entry) {fireEvent.click(entry); return within(root).getByTestId(testId);}
    fireEvent.click(button);
  }
  throw new Error(`No PivotTable item menu opens ${testId}`);
}

/** Drags a field-list row (`pivot-drag-field-<id>`) or an area item (`pivot-drag-item-<id>`) to the end of an area. */
export function dragPivotField(root: HTMLElement, sourceTestId: string, area: string) {
  const panel = within(root).getByTestId("workbook-pivot-panel");
  // Own-property rects: jsdom has no layout, and a prototype spy would give every element the same rect.
  const setRect = (element: Element, rect: DOMRect) => Object.defineProperty(element, "getBoundingClientRect", {configurable: true, value: () => rect});
  setRect(panel.querySelector("fieldset")!, new DOMRect(0, 0, 2000, 2000));
  for (const element of panel.querySelectorAll("[data-pivot-drop-area], [data-pivot-drop-item]")) setRect(element, new DOMRect());
  setRect(within(panel).getByTestId(`workbook-pivot-area-${area}`), new DOMRect(1000, 1000, 200, 100));
  const pointer = (target: HTMLElement | Window, type: string, x: number, y: number) => {
    const event = new Event(type, {bubbles: true, cancelable: true});
    Object.assign(event, {pointerId: 7, clientX: x, clientY: y, button: 0, isPrimary: true}); fireEvent(target, event);
  };
  // Auto-scroll runs on animation frames; some harnesses run frames synchronously, which would re-enter the drag.
  const frames = vi.spyOn(window, "requestAnimationFrame").mockReturnValue(1);
  try {
    pointer(within(panel).getByTestId(sourceTestId), "pointerdown", 10, 10);
    pointer(window, "pointermove", 1050, 1090);
    pointer(window, "pointerup", 1050, 1090);
  } finally {frames.mockRestore();}
}
