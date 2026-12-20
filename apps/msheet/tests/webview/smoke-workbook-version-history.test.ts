import {expect, test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";
import {openWorkbookBrowser} from "./workbook-browser";
import {runMenuCommand} from "./workbook-test-controls";

const dialog = `document.querySelector('[data-testid="workbook-version-history"]')`;
const rows = `Array.from(${dialog}?.querySelectorAll('[data-testid="version-history-row"]') ?? [])`;
const shot = async (view: Bun.WebView, name: string) =>
  Bun.write(new URL(`../../../../.tmp/ux/${name}`, import.meta.url), await view.screenshot({format: "png"}));
/** Clicks the button labelled `label` in row `index` of the Version history table. */
const rowButton = (view: Bun.WebView, index: number, label: string) =>
  view.evaluate(`Array.from(${rows}[${index}].querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(label)}).click()`);

/** Three versions of A1 ("First" autosaved, "Second" and "Third" saved), then File > Version history…. */
async function openWithVersions(view: Bun.WebView, language: "en" | "fr") {
  if (language === "fr") {
    await openWorkbookBrowser(view, origin);
    await view.evaluate(`localStorage.setItem('msheet-ui-settings', JSON.stringify({displayLanguage: 'fr'}))`);
  }
  const ui = await openWorkbookBrowser(view, origin);
  await ui.goTo("A1"); await ui.paste("First");
  for (const input of ["Second", "Third"]) {
    await ui.goTo("A1"); await ui.paste(input);
    await runMenuCommand(view, "file-save");
    await ui.wait(`!!document.querySelector('[data-testid="workbook-save-confirmation"]')`);
  }
  await runMenuCommand(view, "file-version-history");
  await ui.wait(`${rows}.length`, "3");
  return ui;
}

test("File > Version history… lists the versions, restores an older one and the cell content changes", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
  try {
    const ui = await openWithVersions(view, "en");
    expect(await view.evaluate(`${rows}.map(row => row.querySelector('[data-testid="version-history-kind"]').textContent)`)).toEqual(["Manual save", "Manual save", "Autosave"]);
    expect(await view.evaluate(`${rows}.map(row => row.textContent.includes('Current'))`)).toEqual([true, false, false]);
    await shot(view, "version-history-en.png");
    const widths = `Array.from(${dialog}.querySelectorAll('th')).map(cell => Math.round(cell.getBoundingClientRect().width))`, before = await view.evaluate(widths);
    await rowButton(view, 2, "Restore");
    const confirmation = `${dialog}.querySelector('[data-testid="version-history-confirmation"]')`;
    await ui.wait(`!!${confirmation}?.textContent.startsWith('Restore the version from')`);
    // The confirmation opens under its row without moving the columns, and every row's actions fit the dialog.
    expect(await view.evaluate(widths)).toEqual(before);
    expect(await view.evaluate(`(() => {const box = ${dialog}.getBoundingClientRect(); return ${rows}.every(row => Array.from(row.querySelectorAll('button')).every(button => button.getBoundingClientRect().right <= box.right));})()`)).toBe(true);
    await shot(view, "version-history-restore-confirm.png");
    await view.evaluate(`Array.from(${confirmation}.querySelectorAll('button')).find(button => button.textContent.trim() === 'Restore').click()`);
    await ui.wait(`!${dialog}`);
    await ui.wait(`!!document.querySelector('[data-testid="workbook-version-restored"]')`);
    await ui.goTo("A1"); await ui.value("First");
    expect((await ui.document()).sheets["sheet-1"].cells.find((cell: {row: number; col: number}) => cell.row === 0 && cell.col === 0)?.data.content.input).toBe("First");
    await runMenuCommand(view, "file-version-history");
    await ui.wait(`${rows}.length`, "3");
    expect(await view.evaluate(`${rows}.map(row => row.querySelector('[data-testid="version-history-kind"]').textContent)`)).toEqual(["Manual save", "Manual save", "Autosave"]);
    await view.evaluate(`Array.from(${dialog}.querySelectorAll('button')).find(button => button.textContent.trim() === 'Close').click()`);
    await ui.wait(`!${dialog}`);
    await runMenuCommand(view, "file-new-workbook");
    await ui.wait(`!!document.querySelector('[data-testid="workbook-workspace"]')`);
    await Bun.sleep(300);
    await runMenuCommand(view, "file-version-history");
    await ui.wait(`!!${dialog}?.querySelector('[data-testid="version-history-empty"]')`);
    await shot(view, "version-history-empty.png");
  } catch (error) {await captureFailure(view, "version-history-failure"); throw error;}
}, 60_000);

test("Version history in French", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
  try {
    await openWithVersions(view, "fr");
    expect(await view.evaluate(`${rows}.map(row => row.querySelector('[data-testid="version-history-kind"]').textContent)`))
      .toEqual(["Enregistrement manuel", "Enregistrement manuel", "Enregistrement automatique"]);
    await shot(view, "version-history-fr.png");
  } catch (error) {await captureFailure(view, "version-history-fr-failure"); throw error;}
}, 60_000);
