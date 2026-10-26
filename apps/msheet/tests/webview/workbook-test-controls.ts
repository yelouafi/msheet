import {APP_MENU_DEFINITIONS, type AppMenuNode} from "../../src/ui/app-menu-schema";
import {waitForExpression} from "./harness";

/**
 * Opens a collapsible inspector panel section (its content mounts only while open) and waits for its content.
 * `selector` selects the section (by its data-testid).
 */
export async function openPanelSection(view: Bun.WebView, selector: string) {
  const toggle = `${selector} > [data-panel-section-toggle]`;
  // The toggle is disabled with the panel while a command is pending.
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(toggle)})?.matches(':enabled')`, "true");
  await view.evaluate(`(() => {const toggle = document.querySelector(${JSON.stringify(toggle)});
    toggle.scrollIntoView({block: 'center'}); if (toggle.getAttribute('aria-expanded') !== 'true') toggle.click();})()`);
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(`${toggle} + div`)})`, "true");
}

/** Opens a PivotTable value field's settings popover from its chip; resolves to the popover's selector. */
export async function openPivotValueSettings(view: Bun.WebView, measureId: string) {
  const popover = `[data-testid="workbook-pivot-measure-${measureId}"]`, chip = `[data-testid="workbook-pivot-measure-toggle-${measureId}"]`;
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(chip)})?.matches(':enabled')`, "true");
  await view.evaluate(`(() => {if (!document.querySelector(${JSON.stringify(popover)})) {const chip = document.querySelector(${JSON.stringify(chip)});
    chip.scrollIntoView({block: 'center'}); chip.click();}})()`);
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(`${popover} select`)})`, "true");
  return popover;
}

/**
 * Commands that have no toolbar slot (docs/ui-shell.md, "Toolbar"), by the label of the toolbar button they once had:
 * a test asking for that button runs the menu bar command instead.
 */
export const MENU_ONLY_TOOLBAR_COMMANDS: Readonly<Record<string, string>> = {
  "Insert chart": "insert-chart", "Create PivotTable": "insert-pivot-table", "Create table": "create-table", "Settings": "settings",
  "Find": "find", "Create filter": "create-filter", "Clear filter": "clear-filter", "Trim whitespace": "trim-whitespace",
  "Text to columns": "text-to-columns", "Remove duplicates": "remove-duplicates",
};

/** Clicks the enabled button named `label` in `root`; a former toolbar command with no such button runs from the menu bar. */
export async function clickButtonOrMenuCommand(view: Bun.WebView, label: string, root = "body") {
  const found = await view.evaluate(`Array.from(document.querySelector(${JSON.stringify(root)})?.querySelectorAll('button') ?? []).some(button =>
    (button.textContent.trim() === ${JSON.stringify(label)} || button.getAttribute('aria-label') === ${JSON.stringify(label)}) && !button.disabled)`);
  const commandId = MENU_ONLY_TOOLBAR_COMMANDS[label];
  if (!found && commandId) {await runMenuCommand(view, commandId); return true;}
  return false;
}

/** Locate the current accessible toolbar control, revealing the overflow when its group collapsed. */
export async function clickWorkbookButton(view: Bun.WebView, label: string) {
  if (await clickButtonOrMenuCommand(view, label)) return;
  const locate = () => view.evaluate(`(() => {
    const button = Array.from(document.querySelectorAll('button, [role="button"]')).find(button =>
      button.getAttribute('aria-label') === ${JSON.stringify(label)} || button.textContent.trim() === ${JSON.stringify(label)});
    if (!button || button.disabled || button.getAttribute('aria-disabled') === 'true') throw Error('Missing enabled button: ' + ${JSON.stringify(label)});
    const path = node => {const parts = []; for (; node && node !== document; node = node.parentElement)
      parts.unshift(node.tagName.toLowerCase() + ':nth-child(' + (Array.from(node.parentNode.children).indexOf(node) + 1) + ')'); return parts.join(' > ');};
    const toolbar = button.closest('[hidden]')?.closest('[role="toolbar"]');
    const more = toolbar?.querySelector('button[aria-label="More tools"]');
    return {button: path(button), more: more ? path(more) : null};
  })()`) as Promise<{button: string; more: string | null}>;
  let control = await locate();
  if (control.more) {await view.click(control.more); control = await locate();}
  if (!await view.evaluate(`(() => {const rect = document.querySelector(${JSON.stringify(control.button)}).getBoundingClientRect(); return rect.width > 0 && rect.height > 0;})()`))
    throw Error(`Control is hidden: ${label}`);
  await view.click(control.button);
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

/**
 * Runs a menu bar command with real clicks: its category, each submenu, then the item once it is enabled. Commands
 * that used to sit in the toolbar overflow (file, protection, view, find, table and outline options) live here.
 */
export async function runMenuCommand(view: Bun.WebView, commandId: string) {
  const definition = APP_MENU_DEFINITIONS.find(entry => menuPath(entry.items, commandId));
  if (!definition) throw Error(`No menu holds ${commandId}`);
  const category = `[data-testid="app-menu-bar"] button[aria-controls="app-menu-${definition.category}"]`;
  if (await view.evaluate(`document.querySelector('${category}')?.getAttribute('aria-expanded') !== 'true'`)) await view.click(category);
  for (const submenu of menuPath(definition.items, commandId)!) {
    const trigger = `[data-testid="app-menu-submenu-${definition.category}-${submenu}"]`;
    await waitForMenu(view, `!!document.querySelector('${trigger}')`, trigger);
    await view.click(trigger);
  }
  const item = `[role^="menuitem"][data-command-id="${commandId}"]`;
  await waitForMenu(view, `(() => {const item = document.querySelector('${item}'); return !!item && !item.disabled && item.getBoundingClientRect().width > 0;})()`, item);
  await view.click(item);
}
/** A menu bar command's availability and checked state ("true"/"false", or null for a plain item); the menu is closed again. */
export async function readMenuCommand(view: Bun.WebView, commandId: string) {
  const definition = APP_MENU_DEFINITIONS.find(entry => menuPath(entry.items, commandId));
  if (!definition) throw Error(`No menu holds ${commandId}`);
  const category = `[data-testid="app-menu-bar"] button[aria-controls="app-menu-${definition.category}"]`;
  if (await view.evaluate(`document.querySelector('${category}')?.getAttribute('aria-expanded') !== 'true'`)) await view.click(category);
  for (const submenu of menuPath(definition.items, commandId)!) {
    const trigger = `[data-testid="app-menu-submenu-${definition.category}-${submenu}"]`;
    await waitForMenu(view, `!!document.querySelector('${trigger}')`, trigger);
    await view.click(trigger);
  }
  const item = `[role^="menuitem"][data-command-id="${commandId}"]`;
  await waitForMenu(view, `!!document.querySelector('${item}')`, item);
  const state = await view.evaluate(`(() => {const item = document.querySelector('${item}'); return {enabled: !item.disabled, checked: item.getAttribute('aria-checked')};})()`) as {enabled: boolean; checked: string | null};
  await view.click(category);
  return state;
}

/** Waits until a menu bar command has the expected availability (it opens the menu to read it, then closes it). */
export async function waitForMenuCommandEnabled(view: Bun.WebView, commandId: string, enabled: boolean) {
  for (const deadline = Date.now() + 6000; Date.now() < deadline; await Bun.sleep(100)) if ((await readMenuCommand(view, commandId)).enabled === enabled) return;
  throw Error(`Menu command ${commandId} did not become ${enabled ? "enabled" : "disabled"}`);
}
async function waitForMenu(view: Bun.WebView, expression: string, label: string) {
  for (const deadline = Date.now() + 6000; Date.now() < deadline; await Bun.sleep(50)) if (await view.evaluate(expression) === true) return;
  throw Error(`Menu item not ready: ${label}`);
}

/** Inject a temporary failure at the repository actually used by the source app. */
export async function failNextLibraryOperation(view: Bun.WebView, operation: "save" | "create") {
  await view.evaluate(`(async () => {
    const {IndexedDbWorkbookLibrary} = await import('/src/browser-persistence/workbook-library.ts');
    const original = IndexedDbWorkbookLibrary.prototype[${JSON.stringify(operation)}];
    IndexedDbWorkbookLibrary.prototype[${JSON.stringify(operation)}] = async function() {
      IndexedDbWorkbookLibrary.prototype[${JSON.stringify(operation)}] = original;
      throw new Error('Simulated temporary workbook storage failure');
    };
  })()`);
}
