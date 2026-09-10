import {expect} from "bun:test";
import {loadWorkbookRuntime, type WorkbookSnapshot} from "@msheet/workbook-runtime";
import {openWorkbookBrowser} from "./workbook-browser";
export async function openPivotBrowser(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  const button = async (label: string, root = "body") => {
    await ui.wait(`Array.from(document.querySelector(${JSON.stringify(root)})?.querySelectorAll('button') ?? []).some(button => (button.textContent.trim() === ${JSON.stringify(label)} || button.getAttribute('aria-label') === ${JSON.stringify(label)}) && !button.matches(':disabled'))`);
    await view.evaluate(`(() => {const button = Array.from(document.querySelector(${JSON.stringify(root)}).querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(label)} || button.getAttribute('aria-label') === ${JSON.stringify(label)});
      if (!button || button.disabled) throw Error('Missing enabled button ' + ${JSON.stringify(label)}); button.click();})()`);
  };
  const input = async (selector: string, value: string) => {
    await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(selector)}); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)});
      input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  };
  const select = async (selector: string, value: string) => {
    await ui.wait(`!!document.querySelector(${JSON.stringify(selector)}) && !document.querySelector(${JSON.stringify(selector)}).matches(':disabled')`);
    await view.evaluate(`(() => {const select = document.querySelector(${JSON.stringify(selector)});
      const option = Array.from(select.options).find(option => option.value === ${JSON.stringify(value)});
      if (!option || option.disabled || select.disabled) throw Error('Unavailable selection ' + ${JSON.stringify(selector + ': ' + value)});
      select.value = ${JSON.stringify(value)}; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await ui.saved();
  };
  const create = async (automatic = true, anchor?: string) => {
    await button("Create PivotTable"); await ui.wait(`!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]')`);
    expect(await view.evaluate(`document.querySelector('[role="dialog"] input[type="checkbox"]').checked`)).toBe(false);
    if (anchor) {
      await select('[role="dialog"] select', 'existingSheet');
      await input('[role="dialog"] input:not([type="checkbox"])', anchor);
    }
    if (automatic) await view.click('[role="dialog"] input[type="checkbox"]');
    await view.click('[role="dialog"] button[type="submit"]');
    await ui.wait(`!!document.querySelector('[data-testid="workbook-pivot-panel"]') && !document.querySelector('[role="dialog"]')`);
    await ui.saved();
  };
  const read = async <T>(project: (snapshot: WorkbookSnapshot) => T) => {
    const document = await ui.document(), loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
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
  const move = async (name: string, area: string) => select(`select[aria-label="Move to… ${name}"]`, area);
  return {...ui, button, input, select, create, read, history, reload, move};
}
export const plainPivotValue = (value: unknown) => value && typeof value === "object" && "value" in value ? Number(value.value) : value ?? null;
