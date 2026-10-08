import {openWorkbookBrowser} from "./workbook-browser";
import {expect} from "bun:test";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

const comma = {"Decimal separator": ","};
const french = {Locale: "fr-FR", ...comma, "Thousands separator": "."};

export async function exerciseLocalizedAutocomplete(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.settings(comma);
  await view.click(ui.formula); await view.type("=su");
  await ui.wait(`(() => {const sum = Array.from(document.querySelectorAll('[role="option"]')).find(option => option.textContent.includes('SUM'));
    return !!sum && sum.textContent.includes('Function') && sum.textContent.includes('number1; [number2]; ...');})()`);
  await ui.key("Enter"); await ui.value("=SUM(");
  await ui.wait(`document.querySelector('[data-testid="formula-signature-help"]')?.textContent`, "SUM(number1; [number2]; ...)");
}

export async function exerciseLocalizedSavedFormula(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("=SUM(B1,C1)"); await ui.value("=SUM(B1,C1)");
  await ui.settings(comma); await ui.value("=SUM(B1;C1)"); await ui.saved();
  await view.navigate(origin); await ui.value("=SUM(B1;C1)");
  await view.click(ui.formula);
  await ui.wait(`document.activeElement?.getAttribute('aria-label')`, "Formula bar");
  await ui.wait(`document.querySelector('[data-testid="formula-signature-help"]')?.textContent`, "SUM(number1; [number2]; ...)");
  expect((await ui.cell(0, 0))?.input).toBe("=SUM(B1,C1)");
}

export async function exerciseLocalizedReferenceInsertion(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.goTo("B1"); await ui.paste("20"); await ui.value("20");
  await ui.goTo("A2"); await ui.paste("15"); await ui.value("15"); await ui.goTo("A1"); await ui.settings(french);
  await view.click(ui.formula); await view.type("=SOMME(");
  await ui.key("ArrowDown"); await ui.value("=SOMME(A2");
  await view.type(";"); await ui.key("ArrowRight"); await ui.value("=SOMME(A2;B1");
  await view.type(")"); await ui.key("Enter");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  expect(await ui.cell(0, 0)).toMatchObject({input: "=SUM(A2,B1)", value: {kind: "number", value: 35}});
}

export async function exerciseLocalizedPasteValues(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin), options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  // A native fixture supplies the original custom format through the real file picker.
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  let bytes: Uint8Array;
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "120000"}, {row: 1, col: 0, input: "=A1/1.3"}]});
    await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 1, col: 0, format: {displayFormat: "#,##0.00"}}]});
    bytes = (await new RuntimeMsheetFormatAdapter(options).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Localized.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.value("120000"); await ui.settings(french); await ui.goTo("A2");
  await view.evaluate(`(() => {const data = new DataTransfer(); document.querySelector('${ui.grid}').dispatchEvent(new ClipboardEvent('copy', {clipboardData: data, bubbles: true, cancelable: true}));})()`);
  await ui.goTo("A4");
  await view.evaluate(`(() => {const select = document.querySelector('[data-testid="workbook-paste-special-quick"]'); select.value = 'values'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.value("92307,69");
  expect(await ui.cell(3, 0)).toMatchObject({input: "92307,69", value: {kind: "number", value: 92307.69}});
}

export async function exerciseLocaleSettings(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("2/1/2024\t1.234,5\t=SUM(1,2)"); await ui.value("2/1/2024");
  await ui.settings(french); await ui.goTo("C1"); await ui.value("=SOMME(1;2)");
  const doc = await ui.document(); expect(doc.settings.locale).toBe("fr-FR"); expect(doc.settings.functionLanguage ?? "").toBe("");
  expect((await ui.cell(0, 2))?.input).toBe("=SUM(1,2)");
  expect(await view.evaluate(`JSON.parse(localStorage.getItem('msheet-ui-settings') ?? '{}').displayLanguage ?? ''`)).not.toBe("fr");
}

export async function exerciseFunctionLanguageSettings(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("2/1/2024\tTRUE\t=SUM(1,2)"); await ui.value("2/1/2024");
  await ui.settings({...french, "Function language": "en"}); await ui.goTo("B1"); await ui.value("TRUE");
  await ui.goTo("C1"); await ui.value("=SUM(1;2)");
  expect((await ui.document()).settings).toMatchObject({locale: "fr-FR", functionLanguage: "en"});
}

export async function exerciseDisplayLanguageSettings(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin); await ui.paste("=SUM(1,2)"); await ui.value("=SUM(1,2)");
  const before = await ui.document(); await ui.settings({"Display language": "fr"});
  await ui.wait(`document.querySelector('[role="menuitem"][aria-controls="app-menu-file"]')?.textContent?.trim()`, "Fichier");
  await ui.wait(`!!document.querySelector('button[aria-label^="Annuler"]')`);
  await ui.wait(`JSON.parse(localStorage.getItem('msheet-ui-settings') ?? '{}').displayLanguage`, "fr");
  // Chrome language is host-owned; its change cannot alter workbook semantics.
  await ui.value("=SUM(1,2)");
  expect(await ui.document()).toEqual(before);
  await view.navigate(origin); await ui.value("=SUM(1,2)");
  await ui.wait(`document.querySelector('[role="menuitem"][aria-controls="app-menu-file"]')?.textContent?.trim()`, "Fichier");
  expect(await ui.document()).toEqual(before);
  expect((await ui.document()).settings).not.toHaveProperty("displayLanguage");
}

export const localizationScenarios = [
  ["shows semicolon autocomplete parameter previews in decimal-comma mode", exerciseLocalizedAutocomplete],
  ["redisplays saved formulas and signature help with semicolon separators in decimal-comma mode", exerciseLocalizedSavedFormula],
  ["uses semicolons as formula ref-insert triggers in decimal-comma mode", exerciseLocalizedReferenceInsertion],
  ["pastes formula results as localized frozen values in decimal-comma mode", exerciseLocalizedPasteValues],
  ["updates locale from settings and localizes formula display", exerciseLocaleSettings],
  ["allows splitting function language from spreadsheet locale in settings", exerciseFunctionLanguageSettings],
  ["updates display language from settings and localizes toolbar chrome", exerciseDisplayLanguageSettings],
] as const;
