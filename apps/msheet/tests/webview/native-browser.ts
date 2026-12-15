import {expect} from "bun:test";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {readActiveLibraryBytes} from "./workbook-library-storage";

/** Native input only. evaluate is reserved for observations and diagnostics. */
export async function nativeWorkbookBrowser(view: Bun.WebView, origin: string) {
  const wait = async (expression: string, expected: unknown = true) => {
    const deadline = Date.now() + 8000;
    let actual: unknown;
    do {
      actual = await view.evaluate(expression);
      if (JSON.stringify(actual) === JSON.stringify(expected)) return;
      await Bun.sleep(50);
    } while (Date.now() < deadline);
    expect(actual).toEqual(expected);
  };
  const saved = () => wait(`document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState`, "saved");
  const formula = 'textarea[aria-label="Formula bar"]';
  const value = (value: string) => wait(`document.querySelector('${formula}')?.value`, value);
  const goTo = async (reference: string) => {
    await wait(`document.querySelector('[data-testid="active-cell-label"]')?.disabled`, false);
    await view.click('[data-testid="active-cell-label"]');
    // Finish the name box's scheduled focus selection before typing.
    await view.evaluate(`new Promise(resolve => requestAnimationFrame(() => resolve(true)))`);
    // CDP key chords do not perform macOS editing shortcuts by themselves.
    await view.cdp("Input.dispatchKeyEvent", {type: "keyDown", key: "a", code: "KeyA", modifiers: 4,
      windowsVirtualKeyCode: 65, commands: ["SelectAll"]});
    await view.cdp("Input.dispatchKeyEvent", {type: "keyUp", key: "a", code: "KeyA", modifiers: 4, windowsVirtualKeyCode: 65});
    await view.type(reference);
    await view.press("Enter");
    await wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, reference);
    await wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  };
  const cellPoint = async (row: number, col: number) => view.evaluate(`(() => {
    const r = document.querySelector('[data-testid="grid-viewport-canvas"]').getBoundingClientRect();
    return {x: r.left + 50 + ${DEFAULT_COL_WIDTH} * (${col} + 0.5),
      y: r.top + 24 + ${DEFAULT_ROW_HEIGHT} * (${row} + 0.5)};
  })()`) as Promise<{x: number; y: number}>;
  const editCell = async (row: number, col: number) => {
    const {x, y} = await cellPoint(row, col);
    await view.click(x, y, {clickCount: 2});
    await wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor");
  };
  const document = async () => {
    await saved();
    const raw = await view.evaluate(readActiveLibraryBytes);
    expect(Array.isArray(raw)).toBe(true);
    return (await new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS})
      .import(new Uint8Array(raw as number[]))).document;
  };
  await view.navigate("about:blank");
  await view.cdp("Storage.clearDataForOrigin", {origin, storageTypes: "all"});
  await view.navigate(origin);
  await wait(`!!document.querySelector('[data-testid="workbook-grid"]')`);
  await saved();
  return {wait, saved, formula, value, goTo, cellPoint, editCell, document};
}
