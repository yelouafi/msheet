import {afterAll, beforeAll, expect, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {shellTabScenarios, shellGridScenarios} from "./workbook-shell-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));
for (const [name, width, exercise] of [...shellTabScenarios, ...shellGridScenarios]) test(`compiled shell: ${name}`, async () => {
  await using view = new Bun.WebView({width, height: width === 480 ? 720 : 900, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, 30_000);

// At 1440 only the number format shortcuts collapse (they go first, before the Insert group; owner 2026-10-26).
for (const [width, layout] of [[1920, "full"], [1600, "full"], [1440, "currency"], [800, "collapsed"], [480, "collapsed"]] as const) test(`compiled shell: restored toolbar fits ${width}px and shows only collapsed groups in its overflow`, async () => {
  await using view = new Bun.WebView({width, height: 600, dataStore: "ephemeral"});
  const {openWorkbookBrowser} = await import("./workbook-browser");
  const ui = await openWorkbookBrowser(view, server.origin);
  await ui.wait(`document.querySelector('[data-testid="workbook-command-toolbar"]')?.getBoundingClientRect().height === 35`);
  expect(await view.evaluate(`document.body.scrollWidth <= innerWidth`)).toBe(true);
  await ui.wait(`document.querySelector('[data-testid="workbook-command-toolbar"]')?.dataset.layoutMode === 'full'`, String(layout === "full"));
  // The overflow holds nothing but collapsed toolbar groups: with every group fitting, it has no trigger and no controls.
  const overflowControls = `document.querySelectorAll('[data-testid="workbook-command-toolbar-overflow"] :is(button, select, input)').length`;
  const ungrouped = `Array.from(document.querySelectorAll('[data-testid="workbook-command-toolbar-overflow"] :is(button, select, input)')).filter(control => !control.closest('[data-toolbar-group]')).length`;
  expect(await view.evaluate(ungrouped)).toBe(0);
  // Find stays on the right edge, inside the viewport, at every width; the Insert group (link, chart, filter) collapses
  // only after the number format shortcuts.
  const place = (name: string) => view.evaluate(`(() => {const b = document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="${name}"]'), r = b?.getBoundingClientRect();
    return !b ? "missing" : b.closest('[data-testid="workbook-command-toolbar-overflow"]') ? "overflow" : r.width > 0 && r.left >= 0 && r.right <= innerWidth ? "row" : "hidden";})()`);
  expect(await place("Find")).toBe("row");
  expect(await view.evaluate(`(() => {const find = document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Find"]').getBoundingClientRect();
    return Array.from(document.querySelectorAll('[data-testid="workbook-command-toolbar-content"] :is(button, select, input)')).every(control => control.getBoundingClientRect().right <= find.left);})()`)).toBe(true);
  for (const name of ["Insert link", "Insert chart", "Create filter"]) expect([name, await place(name)]).toEqual([name, layout === "collapsed" ? "overflow" : "row"]);
  const collapsedGroups = `JSON.stringify(Array.from(document.querySelectorAll('[data-testid="workbook-command-toolbar-overflow"] [data-toolbar-group]')).map(group => group.querySelector('button, select, input')?.getAttribute('aria-label')))`;
  if (layout === "currency") expect(await view.evaluate(collapsedGroups)).toBe('["Currency format"]');
  if (layout === "full") {
    expect(await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar-more"]').hidden`)).toBe(true);
    expect(await view.evaluate(overflowControls)).toBe(0);
    return;
  }
  expect(await view.evaluate(`${overflowControls} > 0`)).toBe(true);
  await view.click('[data-testid="workbook-command-toolbar-more"]');
  await ui.wait(`document.querySelector('[data-testid="workbook-command-toolbar-more"]')?.getAttribute('aria-expanded') === 'true'`);
  expect(await view.evaluate(`(() => {const panel=document.querySelector('[data-testid="workbook-command-toolbar-overflow"]'),r=panel.getBoundingClientRect();return r.left >= 0 && r.right <= innerWidth && r.bottom <= innerHeight;})()`)).toBe(true);
  await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar-more"]').focus()`);
  await ui.key("Escape");
  await ui.wait(`document.querySelector('[data-testid="workbook-command-toolbar-overflow"]')?.hidden`);
}, 30_000);
