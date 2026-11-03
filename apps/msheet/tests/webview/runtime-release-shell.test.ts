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

// Rarely used surfaces (src/ui/workspace-surfaces.ts) are not part of the before-grid load: the production build fetches
// their chunk only after the grid is usable (idle preload) and opens them from it.
const surfaceChunk = async () => {
  const manifest: Record<string, {file: string}> = await Bun.file(new URL("../../dist/.vite/manifest.json", import.meta.url)).json();
  const entry = manifest["src/ui/workspace-lazy-surfaces.ts"];
  expect(entry?.file).toMatch(/^assets\/workspace-lazy-surfaces-[\w-]+\.js$/);
  return entry.file.slice("assets/".length);
};
const surfaceChunkFetched = (file: string) => `performance.getEntriesByType('resource').some(entry => entry.name.endsWith('/assets/${file}'))`;

test("compiled shell: the lazy surface chunk loads after the grid is usable, and its surfaces open from it", async () => {
  const file = await surfaceChunk();
  expect(await Bun.file(new URL("../../dist/index.html", import.meta.url)).text()).not.toContain(file);
  await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
  const {openWorkbookBrowser} = await import("./workbook-browser");
  const {runMenuCommand, waitForSurface} = await import("./workbook-test-controls");
  const ui = await openWorkbookBrowser(view, server.origin);
  expect(await view.evaluate(surfaceChunkFetched(file))).toBe(false);
  await ui.wait(surfaceChunkFetched(file), "true", 10_000);
  await runMenuCommand(view, "settings");
  await waitForSurface(view, '[role="dialog"][aria-label="Global settings"]');
  await ui.key("Escape");
  await ui.wait(`!document.querySelector('[role="dialog"]')`);
}, 30_000);

// WebKit never fetches a module URL whose load failed again (kit/lazy-surface.tsx): after a failure the surface chunk is
// imported under a new query string, so Retry recovers once the chunk is reachable.
test("compiled shell: a surface chunk that fails to load shows Close and Retry, and Retry recovers", async () => {
  const file = await surfaceChunk(), dist = new URL("../../dist/", import.meta.url);
  let blocked = true;
  const requests: string[] = [];
  const failing = Bun.serve({hostname: "127.0.0.1", port: 0, async fetch(request) {
    const url = new URL(request.url), path = url.pathname;
    if (path === "/") return new Response(Bun.file(new URL("index.html", dist)), {headers: {"content-type": "text/html"}});
    if (!/^\/assets\/[^/]+$/.test(path)) return new Response("Not found", {status: 404});
    if (path === `/assets/${file}`) requests.push(`${blocked ? "blocked" : "served"}${url.search}`);
    if (blocked && path === `/assets/${file}`) return new Response("Unavailable", {status: 503});
    const asset = Bun.file(new URL(path.slice(1), dist));
    return await asset.exists() ? new Response(asset) : new Response("Not found", {status: 404});
  }});
  try {
    await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
    const {openWorkbookBrowser} = await import("./workbook-browser");
    const {runMenuCommand, waitForSurface} = await import("./workbook-test-controls");
    const ui = await openWorkbookBrowser(view, `http://127.0.0.1:${failing.port}`);
    const error = `document.querySelector('[role="dialog"][data-testid="lazy-surface-error"]')`;
    const failed = () => ui.wait(`${error}?.querySelector('[role="alert"]')?.textContent`, "Check your connection and try again.", 10_000);
    const click = (label: string) => view.evaluate(`Array.from(${error}.querySelectorAll('button')).find(button => button.textContent === ${JSON.stringify(label)}).click()`);
    await runMenuCommand(view, "settings");
    await failed();
    expect(await view.evaluate(`${error}.getAttribute('aria-labelledby') && document.getElementById(${error}.getAttribute('aria-labelledby')).textContent`)).toBe("Couldn’t open Settings");
    expect(await view.evaluate(`Array.from(${error}.querySelectorAll('button')).map(button => button.textContent).join('|')`)).toBe("Close|Retry");
    await click("Close");
    await ui.wait(`!document.querySelector('[role="dialog"]') && document.activeElement === document.querySelector('[data-testid="workbook-grid"]')`);
    // Still unreachable: the next open fails again, under a new URL.
    await runMenuCommand(view, "settings");
    await failed();
    blocked = false;
    await click("Retry");
    await waitForSurface(view, '[role="dialog"][aria-label="Global settings"]');
    expect(requests.at(-1)).toMatch(/^served\?retry=\d+$/);
    expect(requests.filter(entry => entry.startsWith("blocked")).length).toBeGreaterThanOrEqual(2);
    expect(new Set(requests.map(entry => entry.replace(/^\w+/, ""))).size).toBe(requests.length);
    // Every other surface uses the module that loaded: another dialog and a panel open without another request.
    await ui.key("Escape");
    await ui.wait(`!document.querySelector('[role="dialog"]')`);
    await runMenuCommand(view, "remove-duplicates");
    await waitForSurface(view, '[data-testid="workbook-remove-duplicates-dialog"]');
    await ui.key("Escape");
    await ui.wait(`!document.querySelector('[role="dialog"]')`);
    await view.click('[data-testid="workbook-conditional-format-open"]');
    await waitForSurface(view, '[role="complementary"][aria-label="Conditional formatting"]');
    expect(requests.filter(entry => entry.startsWith("served"))).toHaveLength(1);
  } finally {failing.stop(true);}
}, 45_000);

// The lazily loaded inspector panels recover the same way, inline in the rail.
for (const [command, source, name] of [["data-validation", "src/ui/WorkbookDataValidationPanel.tsx", "Data validation"],
  ["named-range-manager", "src/ui/WorkbookNamedRangePanel.tsx", "Named range manager"]] as const) test(`compiled shell: the ${name} panel chunk failing to load recovers on Retry`, async () => {
  const manifest: Record<string, {file: string}> = await Bun.file(new URL("../../dist/.vite/manifest.json", import.meta.url)).json();
  const file = manifest[source]!.file.slice("assets/".length), dist = new URL("../../dist/", import.meta.url);
  let blocked = true;
  const requests: string[] = [];
  const failing = Bun.serve({hostname: "127.0.0.1", port: 0, async fetch(request) {
    const url = new URL(request.url), path = url.pathname;
    if (path === "/") return new Response(Bun.file(new URL("index.html", dist)), {headers: {"content-type": "text/html"}});
    if (!/^\/assets\/[^/]+$/.test(path)) return new Response("Not found", {status: 404});
    if (path === `/assets/${file}`) {
      requests.push(`${blocked ? "blocked" : "served"}${url.search}`);
      if (blocked) return new Response("Unavailable", {status: 503});
    }
    const asset = Bun.file(new URL(path.slice(1), dist));
    return await asset.exists() ? new Response(asset) : new Response("Not found", {status: 404});
  }});
  try {
    await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
    const {openWorkbookBrowser} = await import("./workbook-browser");
    const {runMenuCommand, waitForSurface} = await import("./workbook-test-controls");
    const ui = await openWorkbookBrowser(view, `http://127.0.0.1:${failing.port}`);
    await runMenuCommand(view, command);
    const error = `document.querySelector('[data-testid="inspector-rail"] [data-testid="lazy-surface-error"]')`;
    await ui.wait(`${error}?.querySelector('[role="alert"]')?.textContent`, `${name} could not be loaded. Check your connection and try again.`, 10_000);
    expect(await view.evaluate(`Array.from(${error}.querySelectorAll('button')).map(button => button.textContent).join('|')`)).toBe("Retry");
    blocked = false;
    await view.evaluate(`Array.from(${error}.querySelectorAll('button')).find(button => button.textContent === 'Retry').click()`);
    await waitForSurface(view, `[role="complementary"][aria-label="${name}"]`);
    expect(requests.at(-1)).toMatch(/^served\?retry=\d+$/);
  } finally {failing.stop(true);}
}, 45_000);
