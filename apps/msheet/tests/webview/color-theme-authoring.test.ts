import {test, expect} from "bun:test";
import {mkdir, readdir} from "node:fs/promises";
import {resolve} from "node:path";
import {nativeWorkbookBrowser} from "./native-browser";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {assertColorThemePdf} from "./color-theme-print-pdf";
import {readActiveLibraryBytes} from "./workbook-library-storage";
import {runMenuCommand} from "./workbook-test-controls";

const root = resolve(import.meta.dir, "../../../..");
const source = resolve(root, "packages/workbook-xlsx/test-data/color-themes/custom-source.xlsx");
const slots = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
const palette = ["#fffefd", "#205080", "#e0d0c0", "#102030", "#a02060", "#206040", "#703090", "#806020", "#308070", "#902010", "#104090", "#804060"];
const tint = 0.499984740745262;
function cell(doc: any, sheet: string, row: number, col: number) {
  return doc.sheets[sheet].cells.find((c: any) => c.row === row && c.col === col)?.data;
}
function result(doc: any, id: string, row: number, col: number) {
  return doc.results.cells[id]?.find((c: any) => c.row === row && c.col === col)?.data.value;
}
function originalControls(doc: any) {
  expect(doc.sheetOrder).toHaveLength(2);
  for (const id of doc.sheetOrder) {
    for (const [row, field] of [[2, "textColor"], [4, "bgColor"]] as const) {
      expect([0, 1, 2, 3].map(col => cell(doc, id, row, col)?.format?.[field])).toEqual([
        {kind: "theme", slot: "dk1"}, "#404040", {kind: "theme", slot: "dk1", tint: 0.5}, "#9f9f9f"]);
    }
    for (const [col, color] of [[0, {kind: "theme", slot: "dk1"}], [1, "#404040"], [2, {kind: "theme", slot: "dk1", tint: 0.5}], [3, "#9f9f9f"]] as const)
      expect(doc.sheets[id].borderEdges[`h:6:${col}`].end.style).toEqual({color, width: 2, lineStyle: "solid"});
    expect(cell(doc, id, 8, 5).content).toEqual({kind: "literal", input: "10", value: {kind: "number", value: 10}, source: {kind: "number", isPercent: false, fractionDigits: 0}});
    expect(cell(doc, id, 8, 6).content).toEqual({kind: "literal", input: "20", value: {kind: "number", value: 20}, source: {kind: "number", isPercent: false, fractionDigits: 0}});
    expect(cell(doc, id, 8, 7).content).toEqual({kind: "formula", formula: "=F9+G9"});
    expect(result(doc, id, 8, 7)).toEqual({kind: "number", value: 30});
    expect(cell(doc, id, 8, 0)?.format?.textColor).toBeUndefined();
  }
  expect(doc.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
}
function authoredControls(doc: any) {
  expect(doc.sheetOrder).toHaveLength(2);
  const id = doc.sheetOrder[0];
  expect(cell(doc, id, 2, 5).format.textColor).toEqual({kind: "theme", slot: "dk1"});
  expect(cell(doc, id, 2, 6).format.textColor).toBe("#205080");
  expect(cell(doc, id, 4, 5).format.bgColor).toEqual({kind: "theme", slot: "dk1", tint: 0.499984740745262});
  expect(cell(doc, id, 4, 6).format.bgColor).toBe("#72a7dc");
  const linked = [["h:6:5", "end"], ["h:7:5", "start"], ["v:5:6", "end"], ["v:6:6", "start"]] as const;
  const rgb = [["h:6:6", "end"], ["h:7:6", "start"], ["v:6:6", "end"], ["v:7:6", "start"]] as const;
  expect(linked).toHaveLength(4); expect(rgb).toHaveLength(4);
  for (const [key, owner] of linked) expect(doc.sheets[id].borderEdges[key][owner].style).toEqual({color: {kind: "theme", slot: "dk1", tint: 0.499984740745262}, width: 1, lineStyle: "solid"});
  for (const [key, owner] of rgb) expect(doc.sheets[id].borderEdges[key][owner].style).toEqual({color: "#72a7dc", width: 1, lineStyle: "solid"});
}

// Production entry, ephemeral profile, CDP file uploads and actual downloads.
// All authoring below is trusted browser input; evaluate only observes state/DOM.
for (const width of [1280, 900]) test(`theme authoring and native/XLSX continuation at ${width}`, async () => {
  const output = resolve(root, `.tmp/color-theme/browser/${width}`);
  await mkdir(output, {recursive: true});
  const server = await startCompiledWorkbookServer();
  await using view = new Bun.WebView({width, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
  try {
    const ui = await nativeWorkbookBrowser(view, server.origin);
    await view.cdp("Browser.setDownloadBehavior", {behavior: "allow", downloadPath: output});
    const screenshot = async (name: string) => Bun.write(resolve(output, `${name}.png`), await view.screenshot({format: "png"}));
    const input = async (selector: string, text: string, index = 0) => {
      const point = await view.evaluate(`(() => {const e=document.querySelectorAll(${JSON.stringify(selector)})[${index}],r=e.getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2};})()`);
      await view.click(point.x, point.y);
      await ui.wait(`document.activeElement===document.querySelectorAll(${JSON.stringify(selector)})[${index}]`);
      await view.cdp("Input.dispatchKeyEvent", {type: "keyDown", key: "a", code: "KeyA", modifiers: 4, commands: ["SelectAll"]});
      await view.cdp("Input.dispatchKeyEvent", {type: "keyUp", key: "a", code: "KeyA", modifiers: 4});
      await view.type(text);
      await ui.wait(`document.querySelectorAll(${JSON.stringify(selector)})[${index}]?.value`, text);
    };
    const clickText = async (selector: string, text: string) => {
      const point = await view.evaluate(`(() => {const e=[...document.querySelectorAll(${JSON.stringify(selector)})].find(e=>e.textContent.trim()===${JSON.stringify(text)});if(!e)throw Error('Missing '+${JSON.stringify(text)});const r=e.getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2};})()`);
      await view.click(point.x, point.y);
    };
    const selectOption = async (selector: string, value: string) => {
      // Keep input in the browser rather than opening macOS's native select
      // popup, which does not receive Chrome's Home/End events.
      expect(await view.evaluate(`document.querySelectorAll(${JSON.stringify(selector)}).length`)).toBe(1);
      const focused = `document.activeElement===document.querySelector(${JSON.stringify(selector)})`;
      for (let i = 0; i < 20 && !await view.evaluate(focused); i++) await view.press("Tab");
      await ui.wait(focused);
      for (let attempt = 0; attempt < 2; attempt++) {
        if (await view.evaluate(`document.querySelector(${JSON.stringify(selector)})?.value===${JSON.stringify(value)}`)) break;
        const {target, label} = await view.evaluate(`(() => {const e=document.querySelector(${JSON.stringify(selector)}),target=[...e.options].findIndex(o=>o.value===${JSON.stringify(value)});return {target,label:e.options[target]?.textContent};})()`);
        expect(target).toBeGreaterThanOrEqual(0);
        // Native type-ahead can change the draft language on its first letter,
        // translating the remaining option labels. Refocus before retrying the
        // current label; never author an option value or a DOM event.
        for (const character of label) {
          await view.cdp("Input.dispatchKeyEvent", {type: "char", key: character, text: character, unmodifiedText: character});
        }
        if (attempt === 0 && !await view.evaluate(`document.querySelector(${JSON.stringify(selector)})?.value===${JSON.stringify(value)}`)) {
          await view.press("Tab"); await view.press("Tab", {modifiers: ["Shift"]});
          await ui.wait(focused);
        }
      }
      await ui.wait(`document.querySelector(${JSON.stringify(selector)})?.value`, value);
    };
    const activateButton = async (text: string) => {
      const active = `document.activeElement?.matches('[role="dialog"] button') && document.activeElement.textContent.trim()===${JSON.stringify(text)}`;
      for (let i = 0; i < 30 && !await view.evaluate(active); i++) await view.press("Tab");
      await ui.wait(active);
      await view.press("Enter");
    };
    const command = async (id: string, query: string) => {
      await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
      await input('[data-testid="command-finder-input"]', query);
      await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
      const index = await view.evaluate(`Array.from(document.querySelectorAll('[role="option"]')).findIndex(e=>e.getAttribute('data-command-id')===${JSON.stringify(id)})`);
      expect(index).toBeGreaterThanOrEqual(0);
      for (let i = 0; i < index; i++) await view.press("ArrowDown");
      await ui.wait(`document.querySelector('[role="option"][aria-selected="true"]')?.getAttribute('data-command-id')`, id);
      await view.press("Enter");
      await ui.wait(`!document.querySelector('[data-testid="command-finder-layer"]')`);
    };
    const open = async (path: string) => {
      const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`);
      const {root} = await view.cdp("DOM.getDocument");
      const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
      await view.cdp("DOM.setFileInputFiles", {nodeId, files: [path]});
      await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId!==${JSON.stringify(previous)}`);
      await ui.saved();
    };
    const download = async (extension: string, id: string, query: string, name: string) => {
      // Reopening an export changes its suggested filename. Give every real
      // download its own empty directory so an overwrite cannot hide completion.
      const directory = resolve(output, "downloads", `${name}-${crypto.randomUUID()}`);
      await mkdir(directory, {recursive: true});
      await view.cdp("Browser.setDownloadBehavior", {behavior: "allow", downloadPath: directory});
      await command(id, query);
      let files: string[] = [], deadline = Date.now() + 10000;
      do {files = (await readdir(directory)).filter(file => file.endsWith(extension)); if (files.length) break; await Bun.sleep(50);} while (Date.now() < deadline);
      expect(files).toHaveLength(1);
      const path = resolve(output, name + extension);
      await Bun.write(path, Bun.file(resolve(directory, files[0])));
      return path;
    };
    const edit = async (reference: string, text: string) => {await ui.goTo(reference); await input(ui.formula, text); await view.press("Enter"); await ui.saved();};
    const themeDialog = async () => {await command("workbook-color-themes", "Workbook color themes"); await ui.wait(`!!document.querySelector('[role="dialog"] input[type="text"]')`);};
    const applyPalette = async (dk1: string, all = false) => {
      await themeDialog();
      if (all) for (let i = 0; i < 12; i++) await input('[role="dialog"] input[type="text"]', palette[i], i);
      await input('[role="dialog"] input[type="text"]', dk1, 1);
      await view.click('[role="dialog"] button:last-child'); await ui.wait(`!document.querySelector('[role="dialog"]')`); await ui.saved();
    };
    const ensureVisible = async (selector: string) => {
      if (!await view.evaluate(`!!document.querySelector(${JSON.stringify(selector)})?.getClientRects().length`)) {
        await view.click('[data-testid="workbook-command-toolbar-more"]');
      }
    };
    const picker = async (role: "font" | "fill" | "border", rawTint = false, rgb?: string) => {
      if (role === "border") {
        // Border options open from Format > Border options.
        await runMenuCommand(view, "border-style-options");
      }
      const label = role === "font" ? "Text color" : role === "fill" ? "Background color" : "Border color";
      const trigger = `button[aria-label="${label}"]`;
      await ensureVisible(trigger); await view.click(trigger); await ui.wait(`!!document.querySelector('[role="menu"] [data-color-key]')`);
      await screenshot(`${role}-picker-${rawTint ? "tint" : "plain"}-${rgb ? "rgb" : "theme"}`);
      if (rgb) {
        // End uses the real menu handler to focus Reset and scroll the bounded
        // popup. Only click/type after the intended RGB textbox is visible.
        await view.press("End");
        await ui.wait(`document.activeElement?.textContent.trim()`, "Reset");
        await input('[role="menu"] input:not([type="color"])', rgb); await view.press("Enter");
      }
      else {
        const key = `theme:dk1:${rawTint ? tint : 0}`;
        await view.click(`[role="menu"] [data-color-key="${key}"]`);
      }
      await ui.wait(`!document.querySelector('[role="menu"] [data-color-key]')`);
      if (role === "border") {
        await view.press("Escape");
        await ensureVisible('button[aria-label="Borders"][aria-haspopup="menu"]'); await view.click('button[aria-label="Borders"][aria-haspopup="menu"]');
        // The ordinary preset is the mutation, not merely choosing a preference.
        await clickText('[role="menuitem"]', "Outside borders");
      }
      await ui.saved();
    };
    const canvasColor = async (reference: string, rgb: readonly [number, number, number]) => {
      await ui.goTo(reference);
      const count = await view.evaluate(`(() => {const c=document.querySelector('[data-testid="grid-viewport-canvas"]'),d=c.getContext('2d').getImageData(0,0,c.width,c.height).data,rgb=${JSON.stringify(rgb)};let n=0;for(let i=0;i<d.length;i+=4)if(d[i]===rgb[0]&&d[i+1]===rgb[1]&&d[i+2]===rgb[2])n++;return n;})()`);
      expect(count).toBeGreaterThan(100);
    };
    const printColors = async (name: string, rgb: readonly [number, number, number][]) => {
      await command("print", "Print"); await ui.wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy')`, "false");
      await view.evaluate(`document.fonts.ready.then(()=>true)`);
      await assertColorThemePdf(view, output, name, rgb);
      await view.click('button[aria-label="Close print preview"]');
    };
    await open(source);
    const imported = await ui.document(); originalControls(imported);
    await printColors("print-before", [[64, 64, 64], [159, 159, 159]]);
    const nativeBefore = await view.evaluate(readActiveLibraryBytes);
    await themeDialog(); await input('[role="dialog"] input[type="text"]', "#badvalue", 1);
    expect(await view.evaluate(`document.querySelectorAll('[role="dialog"] input[aria-invalid="true"]').length`)).toBe(1);
    await screenshot("editor-invalid"); await view.press("Escape");
    expect(await view.evaluate(readActiveLibraryBytes)).toEqual(nativeBefore);
    await themeDialog(); await input('[role="dialog"] input[type="text"]', "#abcdef", 1);
    await view.click('[role="dialog"] button:first-child');
    expect(await view.evaluate(readActiveLibraryBytes)).toEqual(nativeBefore);
    // Select a real preset in the detached draft, then edit all twelve slots.
    await themeDialog(); await selectOption('[role="dialog"] select', "office");
    await ui.wait(`document.querySelectorAll('[role="dialog"] input[type="text"]')[1]?.value`, "#000000");
    for (let i = 0; i < 12; i++) await input('[role="dialog"] input[type="text"]', palette[i], i);
    await view.press("Tab"); await screenshot("editor-custom-focus");
    await view.click('[role="dialog"] button:last-child'); await ui.saved();
    const changed = await ui.document(); originalControls(changed);
    expect(changed.sheets).toEqual(imported.sheets);
    expect(changed.colorTheme.colors).toEqual(Object.fromEntries(slots.map((slot, i) => [slot, palette[i]])));
    await view.click('button[aria-label="Undo"]'); await ui.saved(); expect(await ui.document()).toEqual(imported);
    await view.click('button[aria-label="Redo"]'); await ui.saved(); expect(await ui.document()).toEqual(changed);
    await canvasColor("A5", [32, 80, 128]); await canvasColor("B5", [64, 64, 64]);
    await canvasColor("C5", [114, 167, 220]); await canvasColor("D5", [159, 159, 159]);
    await screenshot("grid-custom");
    await printColors("print-after", [[32, 80, 128], [64, 64, 64], [159, 159, 159]]);
    // Both sheets refresh, including inherited source font0; picker is an observed readout.
    for (const sheetId of changed.sheetOrder) {
      await view.click(`[role="tab"][data-sheet-id="${sheetId}"]`); await ui.goTo("A9");
      await ensureVisible('button[aria-label="Text color"]'); await view.click('button[aria-label="Text color"]');
      expect(await view.evaluate(`document.querySelector('[role="menu"] p')?.textContent`)).toContain("Inherited default: Theme colors: Dark 1");
      expect(await view.evaluate(`document.querySelector('[role="menu"] p span')?.style.backgroundColor`)).toBe("rgb(32, 80, 128)");
      await view.press("Escape");
      await canvasColor("A5", [32, 80, 128]); await screenshot(`grid-${sheetId}`);
    }
    await view.click(`[role="tab"][data-sheet-id="${changed.sheetOrder[0]}"]`);
    for (const [reference, role, tinted] of [["F3", "font", false], ["F5", "fill", true], ["F7", "border", true]] as const) {
      await edit(reference, "Authored " + role); await picker(role, tinted);
    }
    for (const [reference, role, rgb] of [["G3", "font", "#205080"], ["G5", "fill", "#72A7dc"], ["G7", "border", "#72a7dc"]] as const) {
      await edit(reference, "RGB " + role); await picker(role, false, rgb);
    }
    const authored = await ui.document(), first = authored.sheetOrder[0];
    authoredControls(authored);
    expect(cell(authored, first, 2, 5).format.textColor).toEqual({kind: "theme", slot: "dk1"});
    expect(cell(authored, first, 4, 5).format.bgColor).toEqual({kind: "theme", slot: "dk1", tint});
    expect(authored.sheets[first].borderEdges["h:6:5"].end.style.color).toEqual({kind: "theme", slot: "dk1", tint});
    await applyPalette("#808080"); originalControls(await ui.document());
    authoredControls(await ui.document());
    expect(cell(await ui.document(), first, 2, 6).format.textColor).toBe("#205080");
    expect(cell(await ui.document(), first, 4, 6).format.bgColor).toBe("#72a7dc");
    // Fixed table + explicit linked override, away from the original 24 twins.
    for (const [ref, text] of [["F12", "Metric"], ["G12", "Value"], ["F13", "North"], ["G13", "12"], ["F14", "South"], ["G14", "24"]]) await edit(ref, text);
    await ui.goTo("F12:G14"); await command("create-table", "Create table");
    await view.click('[role="dialog"] button[type="submit"]'); await ui.wait(`!document.querySelector('[role="dialog"]')`); await ui.saved();
    await ui.goTo("F13"); await picker("font");
    expect(Object.keys((await ui.document()).tables)).toHaveLength(1);
    // Actual native download/reopen and continued palette + numeric/formula editing.
    const native = await download(".msheet", "file-save-copy", "Save copy", "authored-native");
    const beforeNative = await ui.document(); await open(native); expect(await ui.document()).toEqual(beforeNative);
    authoredControls(await ui.document());
    await applyPalette("#404040"); await edit("F10", "11"); await edit("H10", "=F10+G9");
    await ui.goTo("H10"); await ui.value("=F10+G9"); originalControls(await ui.document());
    authoredControls(await ui.document());
    const xlsx = await download(".xlsx", "file-download-xlsx", "XLSX", "authored-xlsx");
    await open(xlsx); originalControls(await ui.document());
    const reopened = await ui.document(), reopenedFirst = reopened.sheetOrder[0];
    authoredControls(reopened);
    expect(cell(reopened, reopenedFirst, 2, 5).format.textColor).toEqual({kind: "theme", slot: "dk1"});
    expect(cell(reopened, reopenedFirst, 4, 5).format.bgColor).toEqual({kind: "theme", slot: "dk1", tint});
    expect(reopened.sheets[reopenedFirst].borderEdges["h:6:5"].end.style.color).toEqual({kind: "theme", slot: "dk1", tint});
    expect(cell(reopened, reopenedFirst, 2, 6).format.textColor).toBe("#205080");
    expect(cell(reopened, reopenedFirst, 12, 5).format.textColor).toEqual({kind: "theme", slot: "dk1"});
    expect(Object.keys(reopened.tables)).toHaveLength(1);
    expect(result(reopened, reopenedFirst, 9, 7)).toEqual({kind: "number", value: 31});
    await applyPalette("#205080"); await edit("F10", "13");
    const final = await ui.document(); await view.reload(); await ui.saved(); expect(await ui.document()).toEqual(final);
    originalControls(final);
    authoredControls(final);
    expect(cell(final, reopenedFirst, 9, 5).content).toEqual({kind: "literal", input: "13", value: {kind: "number", value: 13}, source: {kind: "number", isPercent: false, fractionDigits: 0}});
    expect(cell(final, reopenedFirst, 9, 7).content).toEqual({kind: "formula", formula: "=F10+G9"});
    expect(result(final, reopenedFirst, 9, 7)).toEqual({kind: "number", value: 33});
    await screenshot("grid-reopened");
    const finalXlsx = await download(".xlsx", "file-download-xlsx", "XLSX", "final-for-excel-D");
    expect(await Bun.file(finalXlsx).exists()).toBe(true);
    const beforeLanguageBytes = await view.evaluate(readActiveLibraryBytes);
    // French UI is reached through the actual app preference dialog.
    await command("settings", "Settings");
    const languageSelect = '[role="dialog"] fieldset > div:nth-of-type(2) > select';
    await selectOption(languageSelect, "fr");
    await activateButton("Appliquer");
    await ui.wait(`!!document.querySelector('button[aria-label="Couleur du texte"]')`);
    expect(await view.evaluate(readActiveLibraryBytes)).toEqual(beforeLanguageBytes);
    await ensureVisible('button[aria-label="Couleur du texte"]'); await view.click('button[aria-label="Couleur du texte"]');
    await ui.wait(`!!document.querySelector('[role="menu"] [data-color-key]')`);
    await view.press("ArrowRight"); await screenshot("picker-french-focus");
    expect(await view.evaluate(`document.activeElement?.getAttribute('data-color-key')`)).toContain("theme:");
    await view.press("End");
    await ui.wait(`document.activeElement?.textContent.trim()`, "Réinitialiser");
    await input('[role="menu"] input:not([type="color"])', "invalid");
    expect(await view.evaluate(`document.querySelector('[role="menu"] input:not([type="color"])')?.getAttribute('aria-invalid')`)).toBe("true");
    await screenshot("picker-french-invalid"); await view.press("Escape");
    // Open the French command finder using the same native input route. Its label is "Rechercher des commandes", but
    // Find ("Rechercher") precedes it in the toolbar, so a label prefix would hit Find.
    await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Rechercher des commandes"]');
    await input('[data-testid="command-finder-input"]', "Couleurs du thème");
    await view.click('[role="option"][data-command-id="workbook-color-themes"]');
    await ui.wait(`!!document.querySelector('[role="dialog"] input[type="text"]')`);
    await screenshot("editor-french"); await input('[role="dialog"] input[type="text"]', "incorrect", 1);
    await screenshot("editor-french-invalid"); await view.press("Escape");
    // Restore English through Settings so shared browser helpers keep their contract.
    await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Rechercher des commandes"]');
    await input('[data-testid="command-finder-input"]', "Paramètres"); await view.click('[role="option"][data-command-id="settings"]');
    await selectOption(languageSelect, "en");
    await activateButton("Apply"); await ui.saved();
    expect(await ui.document()).toEqual(final);
    expect(await view.evaluate(readActiveLibraryBytes)).toEqual(beforeLanguageBytes);
    // Actual protected UI, with no edits to a user's workbook/profile.
    await command("protect-sheet", "Protect sheet"); await view.click('[data-testid="protection-apply"]'); await ui.wait(`!document.querySelector('[role="dialog"]')`); await ui.saved();
    await ensureVisible('button[aria-label="Text color"]');
    expect(await view.evaluate(`document.querySelector('button[aria-label="Text color"]').matches(':disabled')`)).toBe(true);
    await screenshot("protected-disabled");
  } catch (error) {
    await Bun.write(resolve(output, "failure.png"), await view.screenshot({format: "png"}));
    await Bun.write(resolve(output, "failure.html"), String(await view.evaluate("document.body.outerHTML")));
    throw error;
  } finally {server.server.stop(true);}
}, 240000);
