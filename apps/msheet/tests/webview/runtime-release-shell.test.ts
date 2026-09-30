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

for (const width of [1440, 800, 480]) test(`compiled shell: restored toolbar fits ${width}px and exposes overflow`, async () => {
  await using view = new Bun.WebView({width, height: 600, dataStore: "ephemeral"});
  const {openWorkbookBrowser} = await import("./workbook-browser");
  const ui = await openWorkbookBrowser(view, server.origin);
  await ui.wait(`document.querySelector('[data-testid="workbook-command-toolbar"]')?.getBoundingClientRect().height === 35`);
  expect(await view.evaluate(`document.body.scrollWidth <= innerWidth`)).toBe(true);
  await view.click('[data-testid="workbook-command-toolbar-more"]');
  await ui.wait(`document.querySelector('[data-testid="workbook-command-toolbar-more"]')?.getAttribute('aria-expanded') === 'true'`);
  expect(await view.evaluate(`(() => {const panel=document.querySelector('[data-testid="workbook-command-toolbar-overflow"]'),r=panel.getBoundingClientRect();return r.left >= 0 && r.right <= innerWidth && r.bottom <= innerHeight;})()`)).toBe(true);
  await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar-more"]').focus()`);
  await ui.key("Escape");
  await ui.wait(`document.querySelector('[data-testid="workbook-command-toolbar-overflow"]')?.hidden`);
}, 30_000);
