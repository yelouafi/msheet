import {act, fireEvent, waitFor, within} from "@testing-library/react";
import {expect, vi} from "vitest";
import {APP_MENU_DEFINITIONS, type AppMenuNode} from "../app-menu-schema";

/**
 * Lays out jsdom toolbars: a toolbar row's content is `width` px wide (less 32px while its More tools trigger shows),
 * each collapsible group in the row takes `groupWidth(group)` px (default 100) and everything else `fixed` px. As in a
 * browser, the content box's `scrollWidth` is at least its client width; its child holds the row's intrinsic width.
 */
export function mockToolbarLayout({width, fixed = 300, groupWidth = () => 100}: {
  width: number; fixed?: number; groupWidth?: (group: Element) => number;
}) {
  const callbacks = new Set<() => void>();
  vi.stubGlobal("ResizeObserver", class {
    callback: () => void;
    constructor(callback: () => void) {this.callback = callback; callbacks.add(callback);}
    observe() {} unobserve() {} disconnect() {callbacks.delete(this.callback);}
  });
  let current = width;
  const isContent = (element: HTMLElement) => element.dataset.testid?.endsWith("-content") === true && element.closest('[role="toolbar"]') !== null;
  const trigger = (element: HTMLElement) => element.closest('[role="toolbar"]')?.querySelector<HTMLElement>('[data-testid$="-more"]');
  vi.spyOn(HTMLElement.prototype, "offsetWidth", "get").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid?.endsWith("-more") && !this.hidden ? 32 : 0;
  });
  vi.spyOn(HTMLElement.prototype, "clientWidth", "get").mockImplementation(function(this: HTMLElement) {
    return isContent(this) ? clientWidth(this) : 0;
  });
  const intrinsic = (content: HTMLElement) => fixed + Array.from(content.querySelectorAll("[data-toolbar-group]")).reduce((sum, group) => sum + groupWidth(group), 0);
  const clientWidth = (content: HTMLElement) => current - (trigger(content)?.hidden === false ? 32 : 0);
  vi.spyOn(HTMLElement.prototype, "scrollWidth", "get").mockImplementation(function(this: HTMLElement) {
    return isContent(this) ? Math.max(clientWidth(this), intrinsic(this)) : 0;
  });
  const rect = HTMLElement.prototype.getBoundingClientRect;
  const box = (width: number) => {const r = {x: 0, y: 0, top: 0, left: 0, bottom: 26, right: width, width, height: 26}; return {...r, toJSON: () => r} as DOMRect;};
  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function(this: HTMLElement) {
    const parent = this.parentElement;
    if (parent && isContent(parent)) return box(intrinsic(parent));
    if (!this.hasAttribute("data-toolbar-group") || !this.closest('[data-testid$="-content"]')) return rect.call(this);
    return box(groupWidth(this));
  });
  return {resize(next: number) {act(() => {current = next; for (const callback of [...callbacks]) callback();});}, callbacks};
}

/** The command toolbar; follows the overflow trigger first when the toolbar is narrow (its collapsed groups are there). */
export function toolbarTools(container: HTMLElement) {
  const toolbar = within(container).getByTestId("workbook-command-toolbar");
  const more = within(toolbar).getByTestId("workbook-command-toolbar-more");
  if (!more.hidden && more.getAttribute("aria-expanded") !== "true") fireEvent.click(more);
  return within(toolbar);
}

export function contextSubmenu(menu: HTMLElement, label: string) {
  fireEvent.click(within(menu).getByRole("menuitem", {name: label}), {detail: 1});
  return within(document.body).getByRole("menu", {name: label});
}

/** The cell context menu's submenu for each nested item id; items not listed sit in the root menu. */
const cellContextItemSubmenus: Readonly<Record<string, string>> = {
  "row.insertBefore": "insert", "row.insertAfter": "insert", "column.insertBefore": "insert", "column.insertAfter": "insert",
  "cellShift.insert.row": "insert", "cellShift.insert.column": "insert",
  "row.delete": "delete", "column.delete": "delete", "cellShift.delete.row": "delete", "cellShift.delete.column": "delete",
  "clear.content": "clear", "clear.formatting": "clear", "clear.all": "clear",
  filterByCellValue: "filter", createFilter: "filter", clearFilter: "filter", reapplyFilter: "filter",
  "fill.down": "fill", "fill.up": "fill", "fill.left": "fill", "fill.right": "fill",
  trimWhitespace: "dataTools", removeDuplicates: "dataTools", dataValidation: "dataTools",
};

/** Waits for the open cell context menu and returns the item `itemId`, opening its submenu first. */
export async function findCellContextItem(itemId: string): Promise<HTMLElement> {
  const menu = await within(document.body).findByTestId("workbook-context-menu");
  const submenu = cellContextItemSubmenus[itemId];
  if (!submenu) return within(menu).getByTestId(`workbook-context-${itemId}`);
  fireEvent.click(within(menu).getByTestId(`workbook-context-${submenu}-trigger`), {detail: 1});
  return within(within(document.body).getByTestId(`workbook-context-${submenu}-menu`)).getByTestId(`workbook-context-${itemId}`);
}

function menuPath(nodes: readonly AppMenuNode[], commandId: string): string[] | null {
  for (const node of nodes) {
    if (node.kind === "command" && node.commandId === commandId) return [];
    if (node.kind === "submenu") {
      const path = menuPath(node.items, commandId);
      if (path) return [node.id, ...path];
    }
  }
  return null;
}

/** Opens the menu bar menu (and submenus) holding `commandId` and returns its item. */
export function appMenuItem(container: HTMLElement, commandId: string) {
  for (const definition of APP_MENU_DEFINITIONS) {
    const path = menuPath(definition.items, commandId);
    if (!path) continue;
    const trigger = container.querySelector<HTMLElement>(`[aria-controls="app-menu-${definition.category}"]`);
    if (!trigger) throw new Error(`Missing ${definition.category} menu`);
    if (trigger.getAttribute("aria-expanded") !== "true") fireEvent.click(trigger);
    for (const submenu of path) fireEvent.click(within(document.body).getByTestId(`app-menu-submenu-${definition.category}-${submenu}`), {detail: 1});
    const item = document.querySelector<HTMLElement>(`[role^="menuitem"][data-command-id="${commandId}"]`);
    if (!item) throw new Error(`Menu command ${commandId} is not available`);
    return item;
  }
  throw new Error(`No menu holds ${commandId}`);
}

/** Runs a menu bar command as a user would; it must be enabled. */
export function runAppMenuCommand(container: HTMLElement, commandId: string) {
  const item = appMenuItem(container, commandId);
  if ((item as HTMLButtonElement).disabled) throw new Error(`Menu command ${commandId} is disabled`);
  fireEvent.click(item);
  return item;
}

/**
 * Runs a command from the command finder as a user would (toolbar button, query by the id's words, click), for
 * commands the finder reaches but the menu bar does not (Save a copy, Download as XLSX, Export CSV/TSV).
 */
export async function runFinderCommand(container: HTMLElement, commandId: string) {
  fireEvent.click(within(container).getByTestId("workbook-command-finder-open"));
  const finder = await waitFor(() => within(document.body).getByTestId("command-finder-layer"));
  fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: commandId.replaceAll("-", " ")}});
  const option = finder.querySelector<HTMLButtonElement>(`[role="option"][data-command-id="${commandId}"]`);
  if (!option) throw new Error(`The command finder does not offer ${commandId}`);
  if (option.disabled) throw new Error(`Finder command ${commandId} is disabled`);
  const label = option.textContent;
  fireEvent.click(option);
  await waitFor(() => expect(within(document.body).queryByTestId("command-finder-layer")).toBeNull());
  return label;
}
