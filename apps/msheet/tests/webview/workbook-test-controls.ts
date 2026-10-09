/** Locate the current accessible control and reveal its toolbar overflow. */
export async function clickWorkbookButton(view: Bun.WebView, label: string) {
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
