import {readActiveSplitPreferences} from "./workbook-library-storage";
import {expect} from "bun:test";
import {openWorkbookBrowser} from "./workbook-browser";

export async function exerciseCombinedSplitPanes(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await ui.paste("split preserved"); await ui.value("split preserved"); await ui.goTo("C3");
  const before = await ui.document();
  for (const command of ["split-horizontally", "split-vertically"]) {
    await view.click('[aria-controls="app-menu-view"]');
    await ui.wait(`!!document.querySelector('[data-testid="app-menu-submenu-view-split"]')`);
    await view.click('[data-testid="app-menu-submenu-view-split"]');
    await ui.wait(`!!document.querySelector('[data-command-id="${command}"]')`);
    await view.click(`[data-command-id="${command}"]`);
  }
  const horizontal = '[data-testid="grid-horizontal-split-bar"]', vertical = '[data-testid="grid-vertical-split-bar"]';
  await ui.wait(`!!document.querySelector('${horizontal}') && !!document.querySelector('${vertical}')`);
  await ui.wait(`(() => {const c = document.querySelector('[data-testid="grid-viewport-canvas"]').getBoundingClientRect();
    const h = document.querySelector('${horizontal}').getBoundingClientRect(), v = document.querySelector('${vertical}').getBoundingClientRect();
    return h.left <= c.left + 1 && h.right >= c.right - 1 && v.top <= c.top + 1 && v.bottom >= c.bottom - 1;})()`);
  const label = async () => String(await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]').value`));
  // Cell hit tests expose pane scrolling through public input, without debug state.
  const point = async (right: boolean, bottom: boolean, wheel?: number) => {
    await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
      const v = document.querySelector('${vertical}').getBoundingClientRect(), h = document.querySelector('${horizontal}').getBoundingClientRect();
      const clientX = ${right} ? v.right + 10 : rect.left + 70, clientY = ${bottom} ? h.bottom + 10 : rect.top + 32;
      if (${wheel !== undefined}) grid.dispatchEvent(new WheelEvent('wheel', {bubbles: true, cancelable: true, clientX, clientY, deltaY: ${wheel ?? 0}}));
      else for (const type of ['pointerdown', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, pointerId: 1, pointerType: "mouse", isPrimary: true, button: 0, buttons: type === "pointerup" ? 0 : 1, clientX, clientY}));
      return new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));})()`);
    return label();
  };
  const initialLower = await point(true, true), initialUpper = await point(true, false);
  await point(false, false); await ui.goTo("C3");
  expect(await point(true, true, 180)).toBe("C3");
  const row = (address: string) => Number(address.match(/\d+$/)?.[0]);
  const lowerRight = await point(true, true), lowerLeft = await point(false, true), upperRight = await point(true, false);
  expect(row(lowerRight)).toBe(row(lowerLeft)); expect(row(lowerRight)).toBeGreaterThan(row(initialLower));
  expect(upperRight).toBe(initialUpper);
  expect(await point(false, false, 1)).toBe(upperRight);
  const selected = await label();
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
    const bar = document.querySelector('${vertical}'), bounds = bar.getBoundingClientRect();
    bar.dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, pointerId: 2, pointerType: "mouse", isPrimary: true, button: 0, buttons: 1, clientX: bounds.left + 3, clientY: rect.top + 100}));
    for (const type of ['pointermove', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, pointerId: 2, pointerType: "mouse", isPrimary: true, button: 0, buttons: type === "pointerup" ? 0 : 1, clientX: rect.left + 50 + (rect.width - 50) * 0.65, clientY: rect.top + 100}));})()`);
  await ui.wait(`document.querySelector('${vertical}')?.getAttribute('aria-valuenow')`, "65");
  expect(await label()).toBe(selected);
  expect(row(await point(true, true))).toBe(row(lowerRight));
  expect(await ui.document()).toEqual(before);
  await view.click('[aria-label="Add sheet"]');
  await ui.wait(`!document.querySelector('${horizontal}') && !document.querySelector('${vertical}')`);
  await view.evaluate(`document.querySelector('[data-testid="workbook-sheet-tabs"] [role="tab"]').click()`);
  await ui.wait(`!!document.querySelector('${horizontal}') && !!document.querySelector('${vertical}')`);
  const restored = await point(true, true); expect(row(restored)).toBe(row(lowerRight));
  await ui.saved(); await view.navigate(origin);
  await ui.wait(`document.querySelector('${vertical}')?.getAttribute('aria-valuenow')`, "65");
  await ui.wait(`!!document.querySelector('${horizontal}')`);
  // Reload restores the local working position: the last clicked lower-right cell stays active.
  await ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, restored);
  await view.click('[aria-controls="app-menu-file"]');
  await ui.wait(`!!document.querySelector('[data-command-id="file-new-workbook"]')`);
  await view.click('[data-command-id="file-new-workbook"]');
  await ui.wait(`!document.querySelector('${horizontal}') && !document.querySelector('${vertical}')`);
  await ui.wait(readActiveSplitPreferences, "{}");
}
