import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {expect} from "bun:test";
import {loadWorkbookRuntime, type WorkbookSnapshot} from "@msheet/workbook-runtime";
import {openWorkbookBrowser} from "./workbook-browser";
import {addPivotField, clickButtonOrMenuCommand, openPanelSection, openPivotValueSettings, revealPivotItemEditor, runPivotItemMenuByName, togglePivotField} from "./workbook-test-controls";
export async function openPivotBrowser(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  const button = async (label: string, root = "body") => {
    if (await clickButtonOrMenuCommand(view, label, root)) return;
    await ui.wait(`Array.from(document.querySelector(${JSON.stringify(root)})?.querySelectorAll('button') ?? []).some(button => (button.textContent.trim() === ${JSON.stringify(label)} || button.getAttribute('aria-label') === ${JSON.stringify(label)}) && !button.matches(':disabled'))`);
    await view.evaluate(`(() => {const button = Array.from(document.querySelector(${JSON.stringify(root)}).querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(label)} || button.getAttribute('aria-label') === ${JSON.stringify(label)});
      if (!button || button.disabled) throw Error('Missing enabled button ' + ${JSON.stringify(label)}); button.click();})()`);
  };
  const input = async (selector: string, value: string) => {
    await ui.wait(`!!document.querySelector(${JSON.stringify(selector)}) && !document.querySelector(${JSON.stringify(selector)}).matches(':disabled')`);
    await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(selector)}); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)});
      input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  };
  const select = async (selector: string, value: string) => {
    await revealPivotItemEditor(view, selector);
    await revealPivotItemEditor(view, selector);
    await ui.wait(`!!document.querySelector(${JSON.stringify(selector)}) && !document.querySelector(${JSON.stringify(selector)}).matches(':disabled')`);
    await view.evaluate(`(() => {const select = document.querySelector(${JSON.stringify(selector)});
      const option = Array.from(select.options).find(option => option.value === ${JSON.stringify(value)});
      if (!option || option.disabled || select.disabled) throw Error('Unavailable selection ' + ${JSON.stringify(selector + ': ' + value)});
      select.value = ${JSON.stringify(value)}; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await ui.saved();
  };
  /**
   * Creates an Empty report, then (`all`) checks every field in the field list in source order, which places numbers in
   * Values as Sum and other fields in Rows: one history step per field after the creation step.
   */
  const create = async (all = true, anchor?: string) => {
    await button("Create PivotTable"); await ui.wait(`document.querySelector('[role="dialog"] h2')?.textContent === 'Create PivotTable'`);
    expect(await view.evaluate(`document.querySelector('[role="dialog"] input[type="radio"][value="recommended"]').checked`)).toBe(true);
    if (anchor) {
      await select('[role="dialog"] select', 'existingSheet');
      await input('[data-testid="workbook-pivot-insert-anchor"]', anchor);
    }
    await view.click('[role="dialog"] input[type="radio"][value="empty"]');
    await view.click('[role="dialog"] button[type="submit"]');
    await ui.wait(`!!document.querySelector('[data-testid="workbook-pivot-panel"]') && !document.querySelector('[role="dialog"]')`);
    await ui.saved();
    if (all) await checkAll();
  };
  /** Checks every unchecked field of the open field list, in source order. */
  const checkAll = async () => {
    const boxes = '[data-testid^="workbook-pivot-field-"] input[type="checkbox"]';
    const count = Number(await view.evaluate(`document.querySelectorAll('${boxes}').length`));
    for (let index = 0; index < count; index++) {
      await ui.wait(`!!document.querySelectorAll('${boxes}')[${index}] && !document.querySelectorAll('${boxes}')[${index}].disabled`);
      await view.evaluate(`document.querySelectorAll('${boxes}')[${index}].click()`);
      await ui.wait(`document.querySelectorAll('${boxes}')[${index}]?.checked === true`);
      await ui.saved();
    }
  };
  const read = async <T>(project: (snapshot: WorkbookSnapshot) => T) => {
    const document = await ui.document(), loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {return project(loaded.runtime.snapshot());} finally {loaded.runtime.dispose();}
  };
  const history = async (before: Awaited<ReturnType<typeof ui.document>>, after: Awaited<ReturnType<typeof ui.document>>) => {
    await button("Undo"); expect(await ui.document()).toEqual(before);
    await button("Redo"); expect(await ui.document()).toEqual(after);
  };
  const reload = async () => {
    const before = await ui.document();
    const tab = String(await view.evaluate(`document.querySelector('[role="tab"][aria-selected="true"]')?.textContent.trim()`));
    await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(before);
    // The native document does not own the active worksheet. Reopen the report.
    await button(tab, '[role="tablist"]');
  };
  /** Moves an area item (by its name) to another area through its options menu. */
  const move = async (name: string, area: string) => {
    await runPivotItemMenuByName(view, name, `Move to ${area[0]!.toUpperCase()}${area.slice(1)}`); await ui.saved();
  };
  /** Places a field at the end of an area (a drag from the field list), or checks it into its default area. */
  const addField = (name: string, area: "filters" | "columns" | "rows" | "values") => addPivotField(view, name, area);
  const toggleField = (name: string) => togglePivotField(view, name);
  const reveal = (selector: string) => revealPivotItemEditor(view, selector);
  /** Types into a live panel field and commits it with Enter. */
  const commit = async (selector: string, value: string) => {
    await input(selector, value);
    await view.evaluate(`document.querySelector(${JSON.stringify(selector)}).dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  };
  /** Opens a collapsible panel section; resolves to its selector. */
  const section = async (selector: string) => {await openPanelSection(view, selector); return selector;};
  /** Opens a value field's settings popover; resolves to its selector. */
  const valueSettings = (measureId: string) => openPivotValueSettings(view, measureId);
  /** Picks "Custom format" in a value field's number format picker and commits `code` there. */
  const customFormat = async (measureId: string, code: string) => {
    await view.evaluate(`document.querySelector('[data-testid="workbook-pivot-measure-format-${measureId}"]').click()`);
    await ui.wait(`Array.from(document.querySelectorAll('[role="menu"] [role="menuitem"]')).some(item => item.textContent.includes('Custom format'))`);
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menu"] [role="menuitem"]')).find(item => item.textContent.includes('Custom format')).click()`);
    await commit(`[data-testid="workbook-pivot-measure-custom-format-${measureId}"]`, code);
  };
  return {...ui, button, input, select, create, checkAll, addField, toggleField, reveal, read, history, reload, move, commit, section, valueSettings, customFormat};
}
export const plainPivotValue = (value: unknown) => value && typeof value === "object" && "value" in value ? Number(value.value) : value ?? null;

export async function dragPivotField(view: Bun.WebView, ui: Awaited<ReturnType<typeof openPivotBrowser>>, sourceId: string, area: string, cancel = false, placement: "start" | "end" = "start") {
    await view.evaluate(`(() => {
      const source = document.querySelector('[data-testid="' + ${JSON.stringify(sourceId)} + '"]');
      source.scrollIntoView({block: 'center'});
      const rect = source.getBoundingClientRect();
      source.dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, pointerId: 84, isPrimary: true, button: 0, buttons: 1, clientX: rect.left + 8, clientY: rect.top + 8}));
    })()`);
    await view.evaluate(`(() => {
      const area = document.querySelector('[data-pivot-drop-area="' + ${JSON.stringify(area)} + '"]');
      area.scrollIntoView({block: 'center'});
      const rect = area.getBoundingClientRect();
      const options = {bubbles: true, cancelable: true, pointerId: 84, isPrimary: true, button: 0, buttons: 1, clientX: rect.left + 16, clientY: ${placement === "end" ? "rect.bottom - 8" : "rect.top + 16"}};
      area.dispatchEvent(new PointerEvent('pointermove', options));
    })()`);
    await ui.wait(`document.querySelector('[data-pivot-drop-area="${area}"]').dataset.pivotDropActive === 'true'`);
    if (cancel) await view.evaluate(`window.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
    await view.evaluate(`(() => {const area = document.querySelector('[data-pivot-drop-area="${area}"]'), rect = area.getBoundingClientRect();
      area.dispatchEvent(new PointerEvent('pointerup', {bubbles: true, cancelable: true, pointerId: 84, isPrimary: true, button: 0, buttons: 0, clientX: rect.left + 16, clientY: ${placement === "end" ? "rect.bottom - 8" : "rect.top + 16"}}));})()`);
    await ui.wait(`!document.querySelector('[data-pivot-drop-active="true"]')`); await ui.saved();
}
