import {fireEvent, within} from "@testing-library/react";
import {APP_MENU_DEFINITIONS, type AppMenuNode} from "../app-menu-schema";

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
