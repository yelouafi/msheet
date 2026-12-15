import {expect} from "bun:test";
import {execFileSync} from "node:child_process";
import {mkdir} from "node:fs/promises";
import {resolve} from "node:path";
import {nativeWorkbookBrowser} from "./native-browser";
import {selectDelimitedColumnText} from "./workbook-delimited-import-behavior";

const dialog = '[data-testid="delimited-import-dialog"]';
const allText = '[data-testid="delimited-import-all-text"]';
const apply = '[data-testid="delimited-import-apply"]';
const cancel = `${dialog} button:not([data-testid])`;
const next = '[data-testid="delimited-import-next"]';
const previous = '[data-testid="delimited-import-previous"]';
const preview = `${dialog} table`;

/** Production entry only; evaluation observes layout/state, native input authors every change. */
export async function exerciseDelimitedPreviewLayout(view: Bun.WebView, origin: string, width: number) {
  const ui = await nativeWorkbookBrowser(view, origin);
  const output = resolve(import.meta.dir, "../../../../.tmp/usability");
  await mkdir(output, {recursive: true});
  const screenshot = async (phase: string) => Bun.write(resolve(output,
    `csv-${process.env.MSHEET_DELIMITED_SCREENSHOT_PREFIX ?? "fixed"}-${width}-${phase}.png`), await view.screenshot({format: "png"}));
  const open = async () => {
    const {root} = await view.cdp("DOM.getDocument");
    const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: root.nodeId, selector: '[data-testid="delimited-text-file-input"]'});
    await view.cdp("DOM.setFileInputFiles", {nodeId, files: [resolve(import.meta.dir,
      "../../../../docs/fixtures/practical-workflows/contacts.csv")]});
    await ui.wait(`!!document.querySelector('${dialog}')`);
    // Import, the forward action, takes the initial focus; the delimiter is sniffed from the file.
    await ui.wait(`document.activeElement?.textContent`, "Import");
    expect(await view.evaluate(`document.querySelector('[data-testid="delimited-import-delimiter"]').value`)).toBe(",");
  };
  const controls = [allText, previous, next, '[data-testid="delimited-import-formulas"]', cancel, apply];
  const bounds = async () => {
    const geometry = await view.evaluate(`(() => {
      const d = document.querySelector('${dialog}').getBoundingClientRect();
      const inside = r => r.width > 0 && r.height > 0 && r.left >= d.left && r.right <= d.right &&
        r.top >= d.top && r.bottom <= d.bottom && r.left >= 0 && r.right <= innerWidth && r.top >= 0 && r.bottom <= innerHeight;
      const nodes = [document.querySelector('${dialog} fieldset'), document.querySelector('${preview}').parentElement,
        ...${JSON.stringify(controls)}.map(selector => document.querySelector(selector))];
      return {dialogInside: inside(d), bodyWidth: document.body.scrollWidth, viewport: innerWidth,
        contained: nodes.map(node => inside(node.getBoundingClientRect())),
        hit: ${JSON.stringify(controls)}.map(selector => {const node = document.querySelector(selector), r = node.getBoundingClientRect();
          return node.contains(document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2));})};
    })()`) as {dialogInside: boolean; bodyWidth: number; viewport: number; contained: boolean[]; hit: boolean[]};
    expect(geometry.dialogInside).toBe(true);
    expect(geometry.bodyWidth).toBeLessThanOrEqual(geometry.viewport);
    expect(geometry.contained).toEqual([true, true, true, true, true, true, true, true]);
    expect(geometry.hit).toEqual([true, true, true, true, true, true]);
  };
  const pointer = async (selector: string) => {
    await bounds();
    const point = await view.evaluate(`(() => {const node = document.querySelector('${selector}'), r = node.getBoundingClientRect();
      return {x: r.left + r.width / 2, y: r.top + r.height / 2, enabled: !node.disabled};})()`);
    expect(point.enabled).toBe(true);
    await view.click(point.x, point.y);
  };
  const focus = async (selector: string, backwards = false) => {
    for (let i = 0; i < 24 && !await view.evaluate(`document.activeElement?.matches('${selector}')`); i++)
      await view.press("Tab", backwards ? {modifiers: ["Shift"]} : {});
    await ui.wait(`document.activeElement?.matches('${selector}')`);
  };
  const choices = async (expected: string[]) => {
    const actual = await view.evaluate(`Array.from(document.querySelectorAll('${dialog} select[data-testid^="delimited-import-column-"]'), node => node.value)`);
    expect(actual).toEqual(expected);
  };
  const history = () => view.evaluate(`['Undo', 'Redo'].map(label => document.querySelector(
    '[data-testid="workbook-command-toolbar"] button[aria-label="' + label + '"]').disabled)`);
  const closed = async () => {
    await ui.wait(`!document.querySelector('${dialog}')`);
    await ui.wait(`document.activeElement?.dataset.testid`, "workbook-grid");
    await ui.saved();
  };
  // Both undo and redo are available before each cancellation, rather than vacuously empty history.
  await ui.goTo("A1"); await ui.editCell(0, 0); await view.type("keep"); await view.press("Enter"); await ui.saved();
  await ui.goTo("A2"); await ui.editCell(1, 0); await view.type("redo me"); await view.press("Enter"); await ui.saved();
  await view.press("z", {modifiers: ["Meta"]}); await ui.goTo("A2"); await ui.value("");
  const before = await ui.document();
  expect(await history()).toEqual([false, false]);

  await open(); await screenshot("open"); await bounds();
  const raw = await view.evaluate(`Array.from(document.querySelectorAll('${preview} tbody td'), node => node.textContent)`);
  expect(raw).toHaveLength(80);
  for (const value of ["00001", "+441234560000", "12345678901234500", "Chloé 東京 1", "one\ntwo",
    '=HYPERLINK("http://127.0.0.1:9/literal","Invoice")']) expect(raw).toContain(value);
  expect(await view.evaluate(`document.querySelector('[data-testid="delimited-import-formulas"]').checked`)).toBe(false);
  await choices(["automatic", "automatic", "automatic", "automatic", "automatic", "automatic", "automatic", "automatic"]);
  await selectDelimitedColumnText(view, ui, 0);
  await pointer(next);
  await selectDelimitedColumnText(view, ui, 8);
  await pointer(previous);
  await choices(["text", "automatic", "automatic", "automatic", "automatic", "automatic", "automatic", "automatic"]);
  await pointer(next); await choices(["text", "automatic"]);
  // Pointer all-text on page two must include the eight off-page columns.
  await pointer(allText); await choices(["text", "text"]);
  await pointer(previous); await choices(["text", "text", "text", "text", "text", "text", "text", "text"]);

  const scroll = await view.evaluate(`(() => {const p = document.querySelector('${preview}').parentElement, r = p.getBoundingClientRect();
    return {width: p.clientWidth, scrollWidth: p.scrollWidth, height: p.clientHeight, scrollHeight: p.scrollHeight,
      left: p.scrollLeft, top: p.scrollTop, focusable: p.tabIndex >= 0, x: r.left + r.width / 2, y: r.top + r.height / 2};})()`);
  expect(scroll.focusable).toBe(true);
  expect(scroll.scrollWidth).toBeGreaterThan(scroll.width);
  expect(scroll.scrollHeight).toBeGreaterThan(scroll.height);
  await view.cdp("Input.dispatchMouseEvent", {type: "mouseWheel", x: scroll.x, y: scroll.y, deltaX: 500, deltaY: 0});
  await ui.wait(`document.querySelector('${preview}').parentElement.scrollLeft > ${scroll.left}`);
  await view.cdp("Input.dispatchMouseEvent", {type: "mouseWheel", x: scroll.x, y: scroll.y, deltaX: 0, deltaY: 500});
  await ui.wait(`document.querySelector('${preview}').parentElement.scrollTop > ${scroll.top}`);
  await ui.wait(`(() => {const table = document.querySelector('${preview}'), p = table.parentElement.getBoundingClientRect(),
    row = table.querySelector('tbody tr:last-child').getBoundingClientRect();
    return row.height > 0 && row.top >= p.top && row.bottom <= p.bottom;})()`);
  await bounds(); await screenshot("scrolled");
  await pointer(cancel); await closed();
  expect(await ui.document()).toEqual(before); expect(await history()).toEqual([false, false]);

  await open();
  await choices(["automatic", "automatic", "automatic", "automatic", "automatic", "automatic", "automatic", "automatic"]);
  // Tab and Shift-Tab operate the controls without a DOM focus call.
  await focus(allText, true); await view.press("Enter");
  await choices(["text", "text", "text", "text", "text", "text", "text", "text"]);
  await focus(cancel); await view.press(" "); await closed();
  expect(await ui.document()).toEqual(before); expect(await history()).toEqual([false, false]);
  await open(); await view.press("Escape"); await closed();
  expect(await ui.document()).toEqual(before); expect(await history()).toEqual([false, false]);

  const importText = async (keyboard: boolean) => {
    await open(); await choices(["automatic", "automatic", "automatic", "automatic", "automatic", "automatic", "automatic", "automatic"]);
    await pointer(allText);
    if (keyboard) {await focus(apply); await view.press("Enter");}
    else await pointer(apply);
    await ui.wait(`!document.querySelector('${dialog}')`); await ui.saved();
  };
  await importText(true);
  const imported = await ui.document();
  expect(imported.sheetOrder).toHaveLength(2);
  const cells = imported.sheets[imported.sheetOrder[1]].cells;
  expect(cells).toHaveLength(610);
  // Compare every authored field to the retained independent fixture (not the production CSV parser).
  const fields = JSON.parse(execFileSync("python3", ["-c",
    "import csv,json,sys; print(json.dumps(list(csv.reader(open(sys.argv[1], newline='', encoding='utf-8')))))",
    resolve(import.meta.dir, "../../../../docs/fixtures/practical-workflows/contacts.csv")], {encoding: "utf8"})) as string[][];
  expect(fields).toHaveLength(61);
  for (const [row, values] of fields.entries()) {
    expect(values).toHaveLength(10);
    for (const [col, value] of values.entries())
      expect(cells.find(cell => cell.row === row && cell.col === col)?.data.content)
        .toMatchObject({kind: "literal", value, source: {kind: "text"}});
  }
  for (const [row, col, value] of [[1, 0, "00001"], [1, 1, "+441234560000"], [1, 2, "12345678901234500"],
    [1, 3, '=HYPERLINK("http://127.0.0.1:9/literal","Invoice")'], [1, 4, "Chloé 東京 1"], [1, 5, "one\ntwo"],
    [60, 0, "00060"], [60, 1, "+441234560059"], [60, 2, "12345678901234559"], [60, 4, "Chloé 東京 60"],
    [60, 8, "TRUE"], [60, 9, "B"]] as const)
    expect(cells.find(cell => cell.row === row && cell.col === col)?.data.content)
      .toMatchObject({kind: "literal", value, source: {kind: "text"}});
  expect(cells.filter(cell => cell.data.content.kind === "literal" && cell.data.content.source?.kind === "text")).toHaveLength(610);
  await view.press("z", {modifiers: ["Meta"]}); await ui.goTo("A2"); await ui.value("");
  expect(await ui.document()).toEqual(before);
  await view.press("z", {modifiers: ["Meta", "Shift"]});
  await ui.wait(`!!document.querySelector('[role="tab"][data-sheet-id="${imported.sheetOrder[1]}"]')`);
  await ui.saved();
  expect(await ui.document()).toEqual(imported);
  // Complement keyboard import with a fresh pointer import after undo.
  await view.press("z", {modifiers: ["Meta"]}); await ui.goTo("A2"); await ui.value("");
  expect(await ui.document()).toEqual(before);
  await importText(false);
  const pointerImported = await ui.document();
  expect(pointerImported.sheetOrder).toHaveLength(2);
  expect(pointerImported.sheets[pointerImported.sheetOrder[1]].cells).toEqual(cells);
  await view.reload(); await ui.saved(); expect(await ui.document()).toEqual(pointerImported);
  expect(await view.evaluate("location.origin")).toBe(origin);
}
