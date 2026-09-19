import {expect} from "bun:test";
import {openWorkbookBrowser} from "./workbook-browser";
const editor = 'textarea[aria-label="Cell editor"]', menu = '[data-testid="formula-autocomplete-menu"]', signature = '[data-testid="formula-signature-help"]';
async function setup(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  const active = (label: string) => ui.wait(`document.querySelector('[data-testid="active-cell-label"]')?.value`, label);
  const edit = async () => {await view.evaluate(`document.querySelector('${ui.grid}').focus()`); await ui.key("=");
    await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor");};
  const editValue = (value: string) => ui.wait(`document.querySelector('${editor}')?.value`, value);
  const name = async (name: string) => {await ui.goTo(name); await active(name); await view.evaluate(`document.querySelector('${ui.grid}').focus()`);};
  return {...ui, active, edit, editValue, name};
}

async function powers(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin);
  for (const [column, reference, input, value] of [[0, "A1", "12", 12], [1, "B1", "=A1^2", 144], [2, "C1", "=(A1+5)%", 0.17]] as const) {
    await ui.goTo(reference); await view.click(ui.formula); await view.type(input); await ui.value(input); await ui.key("Enter");
    await ui.active(reference); await ui.value(input);
    expect(await ui.cell(0, column)).toMatchObject({input, value: {kind: "number", value}});
  }
}
async function autocompletePlacement(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin); await view.evaluate(`document.querySelector('${ui.grid}').focus()`);
  for (let i = 0; i < 10; i++) await ui.key("ArrowDown");
  for (let i = 0; i < 5; i++) await ui.key("ArrowRight");
  await ui.active("F11"); await ui.edit(); await view.type("su");
  await ui.wait(`document.querySelector('${menu}')?.textContent.includes('SUM')`);
  await ui.wait(`(() => {const m = document.querySelector('${menu}').getBoundingClientRect(), e = document.querySelector('${editor}').getBoundingClientRect(), f = document.querySelector('${ui.formula}').getBoundingClientRect();
    return Math.abs(m.left - e.left) <= 24 && m.top >= e.bottom - 2 && m.top <= e.bottom + 16 && m.top > f.bottom + 120;})()`);
  // A keyboard completion must keep the caret at the end of the new draft.
  await ui.key("Enter"); await ui.editValue("=SUM(");
  await ui.wait(`String(document.querySelector('${editor}').selectionStart)`, "5");
  await ui.wait(`document.querySelector('${signature}')?.textContent`, "SUM(number1, [number2], ...)");
  await view.type("1,2)"); await ui.key("Enter"); await ui.active("F12");
  expect(await ui.cell(10, 5)).toMatchObject({input: "=SUM(1,2)", value: {kind: "number", value: 3}});
}
async function autocompleteKeys(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin); await ui.edit(); await view.type("su");
  const selected = (index: number) => ui.wait(`document.querySelector('[data-testid="formula-autocomplete-option-${index}"]')?.getAttribute('aria-selected')`, "true");
  await selected(0); await ui.key("ArrowDown"); await selected(1); await ui.key("ArrowDown"); await selected(2);
  await ui.key("Escape"); await ui.wait(`!document.querySelector('${menu}')`); await ui.editValue("=su");
}
async function narrowedAutocomplete(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin); await ui.name("Sales");
  for (let i = 0; i < 28; i++) await ui.key("ArrowDown");
  await ui.key("ArrowRight"); await ui.active("B29"); await ui.edit(); await view.type("sum(s");
  await ui.wait(`!!document.querySelector('${menu}')`); await view.type("a");
  await ui.wait(`(() => {const options = Array.from(document.querySelectorAll('[data-testid^="formula-autocomplete-option-"]'));
    return options.length === 1 && options[0].getAttribute('aria-selected') === 'true' && options[0].querySelector('.font-medium')?.textContent === 'Sales';})()`);
  await ui.wait(`(() => {const m = document.querySelector('${menu}').getBoundingClientRect(), e = document.querySelector('${editor}').getBoundingClientRect();
    return m.bottom <= e.top + 8 && Math.abs(m.bottom - e.top) <= 8;})()`);
}
async function activeArgument(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin); await view.click(ui.formula); await view.type("=sum(");
  for (const argument of ["number1", "number2"]) {
    if (argument === "number2") await view.type("1,");
    await ui.wait(`document.querySelector('${signature}')?.textContent`, "SUM(number1, [number2], ...)");
    await ui.wait(`document.querySelector('${signature} [aria-current="true"]')?.textContent`, argument);
  }
}
async function existingFormula(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin); await ui.name("HT");
  expect((await ui.document()).namedRanges.HT).toMatchObject({name: "HT", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 0, col: 0}});
  await ui.goTo("B1"); await view.click(ui.formula); await view.type('=IF(HT>100, "gt 100", "lt 100")'); await ui.key("Enter");
  expect((await ui.cell(0, 1))?.input).toBe('=IF(HT>100, "gt 100", "lt 100")');
  const help = async () => {await ui.wait(`document.querySelector('${signature}')?.textContent`, "IF(logical_test, value_if_true, [value_if_false])"); await ui.wait(`!document.querySelector('${menu}')`);};
  await view.click(ui.formula); await help(); await ui.key("Escape");
  await view.evaluate(`(() => {const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]'), rect = canvas.getBoundingClientRect();
    canvas.dispatchEvent(new MouseEvent('dblclick', {clientX: rect.left + 200, clientY: rect.top + 36, bubbles: true, cancelable: true}));})()`);
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Cell editor"); await help();
  await view.evaluate(`(() => {const input = document.querySelector('${editor}'); input.focus(); const target = input.value.indexOf('HT') + 1;
    input.setSelectionRange(target, target); input.dispatchEvent(new KeyboardEvent('keyup', {key: 'ArrowLeft', bubbles: true, cancelable: true}));})()`);
  await help();
}
async function namedReferenceArrows(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin); await ui.goTo("B2"); await ui.name("Revenue");
  await ui.key("ArrowDown"); await ui.key("ArrowDown"); await ui.active("B4"); await ui.edit();
  for (const value of ["=B3", "=Revenue", "=B1"]) {await ui.key("ArrowUp"); await ui.editValue(value);}
}
async function referenceFocus(view: Bun.WebView, origin: string) {
  const ui = await setup(view, origin); await ui.paste("10\t20");
  for (const [target, address, col] of [["Formula bar", "C1", 2], ["Cell editor", "D1", 3]] as const) {
    await ui.goTo(address);
    if (target === "Formula bar") {await view.click(ui.formula); await view.type("=");}
    else await ui.edit();
    for (const [column, input] of [[0, "=A1"], [1, "=A1+B1"]] as const) {
      if (column === 1) await view.type("+");
      await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), rect = grid.getBoundingClientRect();
        for (const type of ['pointerdown', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, pointerId: 1,
          button: 0, isPrimary: true, clientX: rect.left + 60 + ${column} * 100, clientY: rect.top + 34}));})()`);
      await ui.wait(`document.activeElement?.getAttribute('aria-label')`, target);
      await ui.wait(`document.activeElement?.value`, input);
    }
    await ui.key("Enter");
    expect(await ui.cell(0, col)).toMatchObject({input: "=A1+B1", value: {kind: "number", value: 30}});
  }
}
export const formulaEditingScenarios = [
  ["preserves the originating editor focus while picking formula references", referenceFocus],
  ["commits formula-bar edits using exponentiation and postfix percent in a real browser", powers],
  ["shows in-cell autocomplete near the edited cell instead of the formula bar", autocompletePlacement],
  ["supports arrow navigation and escape dismissal in the autocomplete menu", autocompleteKeys],
  ["snaps the narrowed autocomplete results to the matching entry", narrowedAutocomplete],
  ["shows localized function signature help and highlights the active argument", activeArgument],
  ["shows signature help when double-click editing an existing formula and keeps autocomplete hidden on caret moves", existingFormula],
  ["keeps arrow-based formula ref insertion moving after hitting a named cell", namedReferenceArrows],
] as const;
