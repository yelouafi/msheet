import {APP_MENU_DEFINITIONS, type AppMenuNode} from "../../src/ui/app-menu-schema";
import {waitForExpression} from "./harness";

/**
 * Opens a collapsible inspector panel section (its content mounts only while open) and waits for its content.
 * `selector` selects the section (by its data-testid).
 */
export async function openPanelSection(view: Bun.WebView, selector: string) {
  const toggle = `${selector} > [data-panel-section-toggle]`;
  await revealPivotItemEditor(view, selector);
  // The toggle is disabled with the panel while a command is pending.
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(toggle)})?.matches(':enabled')`, "true");
  await view.evaluate(`(() => {const toggle = document.querySelector(${JSON.stringify(toggle)});
    toggle.scrollIntoView({block: 'center'}); if (toggle.getAttribute('aria-expanded') !== 'true') toggle.click();})()`);
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(`${toggle} + div`)})`, "true");
}

/**
 * PivotTable item editors (sort and subtotals, grouping) mount under their item once its options menu opens them. When
 * `selector` names such an editor (`[data-testid="..."]`) that is not shown, open it through the item menu entry whose
 * `data-pivot-opens` lists it. Other selectors are left alone.
 */
export async function revealPivotItemEditor(view: Bun.WebView, selector: string) {
  const id = /^\[data-testid="([^"]+)"\]$/.exec(selector)?.[1];
  if (!id || !/^workbook-pivot-(axis-presentation|manual-grouping|numeric-grouping|date-grouping)-/.test(id)) return;
  if (await view.evaluate(`!!document.querySelector(${JSON.stringify(selector)})`)) return;
  // The item lists the editors its menu opens (data-pivot-editors); its menu entry names the ones it shows (data-pivot-opens).
  const item = `Array.from(document.querySelectorAll('[data-pivot-editors]')).find(item => item.dataset.pivotEditors.split(' ').includes(${JSON.stringify(id)}))`;
  await waitForExpression(view, `!!${item}?.querySelector('[data-testid^="workbook-pivot-item-menu-"]')?.matches(':enabled')`, "true");
  await view.evaluate(`${item}.querySelector('[data-testid^="workbook-pivot-item-menu-"]').click()`);
  const entry = `Array.from(document.querySelectorAll('[role="menu"] [data-pivot-opens]')).find(entry => entry.dataset.pivotOpens.split(' ').includes(${JSON.stringify(id)}))`;
  await waitForExpression(view, `!!${entry}`, "true");
  await view.evaluate(`${entry}.click()`);
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(selector)})`, "true");
}

/** Runs a PivotTable area item's options-menu entry (by its visible text); the item is named by its id. */
export async function runPivotItemMenu(view: Bun.WebView, itemId: string, entry: string) {
  const button = `[data-testid="workbook-pivot-item-menu-${itemId}"]`;
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(button)})?.matches(':enabled')`, "true");
  await view.evaluate(`(() => {const button = document.querySelector(${JSON.stringify(button)}); button.scrollIntoView({block: 'center'}); button.click();})()`);
  await waitForExpression(view, `Array.from(document.querySelectorAll('[role="menu"] [role="menuitem"]')).some(item => item.textContent === ${JSON.stringify(entry)} && !item.disabled)`, "true");
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menu"] [role="menuitem"]')).find(item => item.textContent === ${JSON.stringify(entry)}).click()`);
}

/** Opens a PivotTable value field's settings popover from its item menu; resolves to the popover's selector. */
export async function openPivotValueSettings(view: Bun.WebView, measureId: string) {
  const popover = `[data-testid="workbook-pivot-measure-${measureId}"]`;
  if (!await view.evaluate(`!!document.querySelector(${JSON.stringify(popover)})`)) await runPivotItemMenu(view, measureId, "Value field settings…");
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(`${popover} select`)})`, "true");
  return popover;
}

/**
 * Commands that have no toolbar slot (docs/ui-shell.md, "Toolbar"), by the label of the toolbar button they once had:
 * a test asking for that button runs the menu bar command instead.
 */
export const MENU_ONLY_TOOLBAR_COMMANDS: Readonly<Record<string, string>> = {
  "Create PivotTable": "insert-pivot-table", "Create table": "create-table", "Settings": "settings", "Trim whitespace": "trim-whitespace",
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
/** How a test answers File > Open's reopen dialog for a file already saved in this browser (English labels). */
export type WorkbookReopenChoice = "Keep both" | "Replace saved copy" | "Open saved copy";

/**
 * Opens a disk file through File > Open's input like a user picking it. With `reopen`, asserts the reopen dialog
 * appears (the file is already saved in this browser) and answers it; without, asserts it does not. Waits for the
 * workspace to switch, then dismisses the "You are editing a copy saved in this browser" notice, which covers the top
 * grid rows for its lifetime (docs/ui-shell.md, message area), so the test can interact with the grid.
 */
export async function openDiskWorkbook(view: Bun.WebView, path: string, options: {reopen?: WorkbookReopenChoice} = {}) {
  const previous = await currentWorkbookId(view);
  const {root} = await view.cdp("DOM.getDocument");
  const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
  await view.cdp("DOM.setFileInputFiles", {nodeId, files: [path]});
  await settleOpenedWorkbook(view, previous, options);
}

export async function currentWorkbookId(view: Bun.WebView) {
  return String(await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`));
}

/**
 * The second half of {@link openDiskWorkbook} for tests that hand File > Open a file built in the page: answers (or
 * asserts the absence of) the reopen dialog, waits until the workspace left `previous`, then dismisses the open notice.
 */
export async function settleOpenedWorkbook(view: Bun.WebView, previous: string, options: {reopen?: WorkbookReopenChoice} = {}) {
  const dialog = `document.querySelector('[data-testid="workbook-reopen-dialog"]')`;
  if (options.reopen) {
    await waitForExpression(view, `!!${dialog}`, "true", 10_000);
    const button = `Array.from(${dialog}.querySelectorAll('button')).find(button => button.textContent === ${JSON.stringify(options.reopen)})`;
    await waitForExpression(view, `!!${button}`, "true");
    await view.evaluate(`${button}.scrollIntoView({block: "center"})`);
    const {x, y} = await view.evaluate(`(() => {const rect = ${button}.getBoundingClientRect(); return {x: rect.x + rect.width / 2, y: rect.y + rect.height / 2};})()`) as {x: number; y: number};
    await view.click(x, y);
    await waitForExpression(view, `!${dialog}`, "true");
  }
  const workspace = `document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`;
  await waitForExpression(view, `${workspace} !== ${JSON.stringify(previous)} && !!document.querySelector('[data-testid="workbook-grid"]')`, "true", 15_000);
  await waitForExpression(view, `!!${dialog}`, "false");
  if (options.reopen === "Open saved copy") return;
  // The copy notice is its own row, or the first line of the compatibility warnings row of a file opened with
  // warnings; either row is dismissed whole (tests that read the warnings open files without this helper).
  const row = `(document.querySelector('[data-testid="workbook-file-opened"]') ?? document.querySelector('[data-testid="workbook-file-copy-notice"]')?.closest('[data-testid="workbook-file-warnings"]'))`;
  await waitForExpression(view, `!!${row}`, "true", 10_000);
  const testId = String(await view.evaluate(`${row}.dataset.testid`));
  await view.click(`[data-testid="${testId}"] :is(button[aria-label="Dismiss notification"], button[aria-label="Fermer la notification"])`);
  await waitForExpression(view, `!${row}`, "true");
}

/**
 * Runs a command from the command finder with real clicks (toolbar button, then the option for its id's words): for
 * commands the finder reaches but the menu bar does not (Save a copy, Download as XLSX, Export CSV/TSV).
 */
export async function runFinderCommand(view: Bun.WebView, commandId: string) {
  await view.click('[data-testid="workbook-command-finder-open"]');
  await waitForMenu(view, `document.activeElement?.getAttribute('data-testid') === 'command-finder-input'`, "command finder");
  await view.type(commandId.replaceAll("-", " "));
  const option = `[data-testid="command-finder-layer"] [role="option"][data-command-id="${commandId}"]`;
  await waitForMenu(view, `(() => {const option = document.querySelector('${option}'); return !!option && !option.disabled;})()`, option);
  await view.click(option);
  await waitForMenu(view, `!document.querySelector('[data-testid="command-finder-layer"]')`, "closed command finder");
}

/**
 * File > Save as… by its shortcut (Shift+mod+S), then Enter: downloads with the dialog's defaults (the workbook's name;
 * its source format, else .msheet). Waits until the dialog has closed.
 */
export async function saveAsWithDefaults(view: Bun.WebView) {
  await view.press("s", {modifiers: ["Meta", "Shift"]});
  await waitForExpression(view, `document.activeElement?.getAttribute('data-testid') === 'workbook-save-as-name' && !document.querySelector('[data-testid="lazy-surface-frame"]')`, "true", 15_000);
  await view.press("Enter");
  await waitForExpression(view, `!document.querySelector('[data-testid="workbook-save-as-dialog"]')`, "true", 15_000);
}

/** File > Save as… with real clicks: picks `format` when given, keeps the default name, then Download; waits until it closed. */
export async function runSaveAs(view: Bun.WebView, format?: "xlsx" | "msheet" | "csv" | "tsv") {
  await runMenuCommand(view, "file-save-as");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-save-as-download"]') && !document.querySelector('[data-testid="lazy-surface-frame"]')`, "true", 15_000);
  if (format) await view.click(`[data-testid="workbook-save-as-dialog"] input[type="radio"][value="${format}"]`);
  await view.click('[data-testid="workbook-save-as-download"]');
  await waitForExpression(view, `!document.querySelector('[data-testid="workbook-save-as-dialog"]')`, "true", 15_000);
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
/**
 * Waits until a lazily loaded surface (docs/ui-shell.md, "Lazy surfaces") has mounted: `selector` matches and no lazy
 * slot is still loading. A cold dev server can take seconds to serve the surfaces' module on first open.
 */
export async function waitForSurface(view: Bun.WebView, selector: string, timeoutMs = 15_000) {
  await waitForExpression(view, `!!document.querySelector(${JSON.stringify(selector)}) && ${NO_LAZY_SURFACE_LOADING}`, "true", timeoutMs);
}

/**
 * True when no lazy slot is loading. A loading modal or full-screen surface mounts its input-holding frame at once but
 * its status line only after LAZY_SURFACE_VISUAL_DELAY_MS (kit/lazy-surface.tsx), so the frame is checked too.
 */
const NO_LAZY_SURFACE_LOADING = `!document.querySelector('[data-testid="lazy-surface-pending"], [data-testid="lazy-surface-frame"]')`;

/** Waits until no lazily loaded surface is still loading (call after a command that may open one). */
export async function waitForLazySurfaces(view: Bun.WebView, timeoutMs = 15_000) {
  await waitForExpression(view, NO_LAZY_SURFACE_LOADING, "true", timeoutMs);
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

/**
 * Places a PivotTable field (named as in the field list) at the end of an area by dragging its field-list row there,
 * the field list's path for a specific area (checking a field places it by type).
 */
export async function addPivotField(view: Bun.WebView, name: string, area: "filters" | "columns" | "rows" | "values") {
  const source = String(await view.evaluate(`(() => {const row = Array.from(document.querySelectorAll('[data-testid="workbook-pivot-field-list"] > [data-testid^="workbook-pivot-field-"]'))
    .find(row => row.querySelector('label')?.textContent === ${JSON.stringify(name)}); return row ? 'pivot-drag-field-' + row.dataset.testid.slice('workbook-pivot-field-'.length) : '';})()`));
  if (!source) throw new Error(`No PivotTable field ${name}`);
  const before = await view.evaluate(`document.querySelectorAll('[data-pivot-drop-area="${area}"] [data-pivot-drop-item]').length`);
  await view.evaluate(`(() => {const source = document.querySelector('[data-testid="${source}"]'); source.scrollIntoView({block: 'center'});
    const rect = source.getBoundingClientRect();
    source.dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, pointerId: 85, isPrimary: true, button: 0, buttons: 1, clientX: rect.left + 8, clientY: rect.top + 8}));})()`);
  const at = `const area = document.querySelector('[data-pivot-drop-area="${area}"]'), rect = area.getBoundingClientRect();
    const options = {bubbles: true, cancelable: true, pointerId: 85, isPrimary: true, button: 0, clientX: rect.left + 16, clientY: rect.bottom - 6};`;
  await view.evaluate(`(() => {document.querySelector('[data-pivot-drop-area="${area}"]').scrollIntoView({block: 'nearest'}); ${at} area.dispatchEvent(new PointerEvent('pointermove', {...options, buttons: 1}));})()`);
  await waitForExpression(view, `document.querySelector('[data-pivot-drop-area="${area}"]').dataset.pivotDropActive === 'true'`, "true");
  await view.evaluate(`(() => {${at} area.dispatchEvent(new PointerEvent('pointerup', {...options, buttons: 0}));})()`);
  await waitForExpression(view, `document.querySelectorAll('[data-pivot-drop-area="${area}"] [data-pivot-drop-item]').length === ${Number(before) + 1}`, "true");
  await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
}

/** Checks or unchecks a PivotTable field (named as in the field list) and waits for the save. */
export async function togglePivotField(view: Bun.WebView, name: string) {
  const box = `Array.from(document.querySelectorAll('[data-testid^="workbook-pivot-field-"] label')).find(label => label.textContent === ${JSON.stringify(name)})?.querySelector('input')`;
  await waitForExpression(view, `!!${box} && !${box}.disabled`, "true");
  const checked = await view.evaluate(`${box}.checked`);
  await view.evaluate(`${box}.click()`);
  await waitForExpression(view, `${box}.checked === ${!checked}`, "true");
  await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
}

/** Runs a PivotTable area item's options-menu entry, the item named as shown in its area. */
export async function runPivotItemMenuByName(view: Bun.WebView, name: string, entry: string) {
  const id = String(await view.evaluate(`document.querySelector(${JSON.stringify(`button[aria-label="Options for ${name}"]`)})?.dataset.testid.slice('workbook-pivot-item-menu-'.length) ?? ''`));
  if (!id) throw new Error(`No PivotTable item ${name}`);
  await runPivotItemMenu(view, id, entry);
}
