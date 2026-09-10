import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {expect, test} from "bun:test";
import {mkdtemp, rm, readFile} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {captureFailure, ensureWebviewTmpDir, navigateEnglishSpreadsheet, origin, setSelection, waitForExpression, waitForGridLayoutReady} from "./harness";

// Explicitly opt in: these tests use the macOS pasteboard and restore every
// original pasteboard flavor, rather than simulating ClipboardEvent data.
async function runSystemClipboardScenario(scenario: "rich" | "external") {
  await ensureWebviewTmpDir();
  const temporary = await mkdtemp(join(tmpdir(), "msheet-clipboard-")), saved = join(temporary, "original.plist");
  const marker = `msheet-clipboard-${crypto.randomUUID()}`;
  const executable = join(temporary, "clipboard-helper");
  const run = async (label: string, command: string[], milliseconds: number) => {
    console.info(`System clipboard: ${label}`);
    const process = Bun.spawn(command, {stdout: "pipe", stderr: "pipe"});
    const timeout = setTimeout(() => process.kill("SIGKILL"), milliseconds);
    try {
      const [stdout, stderr, code] = await Promise.all([new Response(process.stdout).text(), new Response(process.stderr).text(), process.exited]);
      if (code !== 0) throw new Error(`Clipboard helper ${label} failed: ${stderr}`);
      return stdout;
    } finally {clearTimeout(timeout);}
  };
  const native = (mode: string) => run(mode, [executable, mode, saved, marker], 10_000);
  const bounded = async <T,>(label: string, operation: Promise<T>) => {
    let timer: ReturnType<typeof setTimeout>;
    try {return await Promise.race([operation, new Promise<never>((_, reject) => {timer = setTimeout(() => reject(new Error(`${label} timed out`)), 8_000);})]);}
    finally {clearTimeout(timer!);}
  };
  let snapshotSaved = false;
  const browser = process.env.MSHEET_SYSTEM_CLIPBOARD_BROWSER ?? (scenario === "external" ? "chrome" : "webkit");
  let chrome: Bun.Subprocess | undefined, chromeUrl: string | undefined;
  let releaseServer: ReturnType<typeof Bun.serve> | undefined;
  const createView = (label: string) => new Proxy(new Bun.WebView({width: 1100, height: 760, dataStore: "ephemeral",
    ...(chromeUrl ? {backend: {type: "chrome", url: chromeUrl}} : {})}), {
    get(view, property) {
      const value = Reflect.get(view, property, view);
      return typeof value === "function" ? (...args: unknown[]) => bounded(`${label}.${String(property)}${property === "click" ? `(${String(args[0])})` : ""}`, Promise.resolve(Reflect.apply(value, view, args))) : value;
    },
  });
  try {
    await run("compile helper", ["swiftc", join(import.meta.dir, "fixtures/system-clipboard.swift"), "-o", executable], 20_000);
    if (browser === "chrome") {
      const profile = join(temporary, "chrome-profile");
      chrome = Bun.spawn([process.env.MSHEET_SYSTEM_CLIPBOARD_CHROME_PATH ?? "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome", `--user-data-dir=${profile}`,
        "--remote-debugging-port=0", "--no-first-run", "--no-default-browser-check", "--no-startup-window"], {stdout: "ignore", stderr: "ignore"});
      const deadline = Date.now() + 10_000;
      while (Date.now() < deadline) {
        try {
          const [port, route] = (await readFile(join(profile, "DevToolsActivePort"), "utf8")).trim().split("\n");
          if (/^\d+$/.test(port) && route.startsWith("/devtools/browser/")) {chromeUrl = `ws://127.0.0.1:${port}${route}`; break;}
        } catch {}
        if (chrome.exitCode !== null) throw new Error("The isolated Chrome browser exited before becoming ready.");
        await Bun.sleep(50);
      }
      if (!chromeUrl) throw new Error("The isolated Chrome browser did not become ready.");
    }
    await native("save"); snapshotSaved = true;
    await using source = createView("source");
    await using target = createView("target");
    await using legacy = createView(scenario === "external" ? "application" : "legacy");
    try {
    await source.navigate(`${origin}/tests/webview/fixtures/system-clipboard.html?role=source&marker=${marker}`);
    await target.navigate(`${origin}/tests/webview/fixtures/system-clipboard.html?role=target&marker=${marker}`);
    for (const view of [source, target]) await waitForExpression(view, `document.querySelector('[data-testid="status"]')?.textContent`, "ready");
    if (scenario === "external") {
      await native("assert-owned");
      await native("write-external");
      expect(JSON.parse(await native("inspect"))).toContain("public.utf8-plain-text");
      await target.click('[data-testid="next-target"]');
      await target.evaluate(`document.querySelector('[data-testid="workbook-grid"]').focus()`);
      await target.evaluate(`(() => {window.__clipboardProbe = {pastes: 0, keyPrevented: null};
        document.addEventListener('paste', event => {window.__clipboardProbe.pastes++; window.__clipboardProbe.matches = event.clipboardData?.getData('text/plain') === ${JSON.stringify(marker + '\t5\t=B9+4')};});
        document.addEventListener('keydown', event => {if (event.key === 'v') window.__clipboardProbe.keyPrevented = event.defaultPrevented;});})()`);
      // A raw modified key does not invoke macOS Paste in this automation path.
      // Forward the browser's editing command; never synthesize ClipboardEvent data.
      // https://chromedevtools.github.io/devtools-protocol/tot/Input/#method-dispatchKeyEvent
      const paste = async (view: Bun.WebView) => {
        if (browser === "chrome") {
          await view.cdp("Input.dispatchKeyEvent", {type: "keyDown", key: "v", code: "KeyV", modifiers: 4,
            windowsVirtualKeyCode: 86, commands: ["Paste"]});
          await view.cdp("Input.dispatchKeyEvent", {type: "keyUp", key: "v", code: "KeyV", modifiers: 4, windowsVirtualKeyCode: 86});
        } else await view.press("v", {modifiers: ["Meta"]});
      };
      await paste(target);
      console.info("System clipboard: keyboard probe", await target.evaluate(`JSON.stringify(window.__clipboardProbe)`));
      await waitForExpression(target, `JSON.parse(document.querySelector('[data-testid="values"]').textContent)[1]?.input`, "=B9+4");
      expect(await target.evaluate(`JSON.parse(document.querySelector('[data-testid="values"]').textContent)[1].value.value`)).toBe(9);
      expect(await target.evaluate(`window.__clipboardProbe.matches`)).toBe(true);
      await captureFailure(target, "system-clipboard-external-verified");
      const dist = join(import.meta.dir, "../../dist");
      if (!await Bun.file(join(dist, "index.html")).exists()) throw new Error("Build the app before running compiled clipboard checks.");
      releaseServer = Bun.serve({hostname: "127.0.0.1", port: 0, async fetch(request) {
        const path = new URL(request.url).pathname;
        if (path !== "/" && !/^\/assets\/[^/]+$/.test(path)) return new Response("Not found", {status: 404});
        const file = Bun.file(join(dist, path === "/" ? "index.html" : path.slice(1)));
        return await file.exists() ? new Response(file) : new Response("Not found", {status: 404});
      }});
      const applicationOrigin = `http://127.0.0.1:${releaseServer.port}`;
      await legacy.navigate(applicationOrigin);
      await waitForExpression(legacy, `String(!!document.querySelector('[data-testid="workbook-grid"]'))`, "true");
      await legacy.click('[data-testid="active-cell-label"]');
      await legacy.evaluate(`document.querySelector('[data-testid="active-cell-label"]').select()`);
      await legacy.type("A9"); await legacy.press("Enter");
      await waitForExpression(legacy, `document.querySelector('[data-testid="active-cell-label"]').value`, "A9");
      await legacy.evaluate(`document.querySelector('[data-testid="workbook-grid"]').focus()`);
      await native("assert-owned"); await paste(legacy);
      await waitForExpression(legacy, `document.querySelector('textarea[aria-label="Formula bar"]')?.value`, marker);
      await waitForExpression(legacy, `document.querySelector('[role="status"]')?.textContent`, "Saved locally");
      const savedDocument = async () => {
        const raw = await legacy.evaluate(`new Promise((resolve, reject) => {
          const open = indexedDB.open('msheet-persistence', 1);
          open.onerror = () => reject(open.error);
          open.onsuccess = () => {const db = open.result, transaction = db.transaction('workbooks', 'readonly');
            const request = transaction.objectStore('workbooks').get('workbook-runtime-v2-autosave');
            request.onsuccess = () => resolve(request.result ?? null); request.onerror = () => reject(request.error);
            transaction.oncomplete = () => db.close();};
        })`);
        if (typeof raw !== "string") throw new Error("Expected a persisted native workbook after paste.");
        return (await new RuntimeMsheetFormatAdapter({}).import(new TextEncoder().encode(raw))).document;
      };
      const waitForSavedCells = async (count: number) => {
        const deadline = Date.now() + 5_000;
        let document = await savedDocument();
        while (document.sheets["sheet-1"].cells.length !== count && Date.now() < deadline) {
          await Bun.sleep(50); document = await savedDocument();
        }
        expect(document.sheets["sheet-1"].cells.length).toBe(count);
        return document;
      };
      const afterPaste = await savedDocument(), loaded = loadWorkbookRuntime(afterPaste, {}, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      try {
        expect(loaded.runtime.snapshot().cell("sheet-1", {row: 8, col: 0})?.input).toBe(marker);
        expect(loaded.runtime.snapshot().cell("sheet-1", {row: 8, col: 2})).toMatchObject({input: "=B9+4", value: {kind: "number", value: 9}});
      } finally {loaded.runtime.dispose();}
      expect(await legacy.evaluate(`document.querySelector('button[aria-label="Undo"]').disabled`)).toBe(false);
      await legacy.click('button[aria-label="Undo"]');
      await waitForExpression(legacy, `document.querySelector('[role="status"]')?.textContent`, "Saved locally");
      expect((await waitForSavedCells(0)).sheets["sheet-1"].cells).toEqual([]);
      await legacy.click('button[aria-label="Redo"]');
      await waitForExpression(legacy, `document.querySelector('[role="status"]')?.textContent`, "Saved locally");
      expect(await waitForSavedCells(3)).toEqual(afterPaste);
      await legacy.navigate(applicationOrigin);
      await waitForExpression(legacy, `String(!!document.querySelector('[data-testid="workbook-grid"]'))`, "true");
      expect(await savedDocument()).toEqual(afterPaste);
      await captureFailure(legacy, "system-clipboard-compiled-verified");
      return;
    }
    await native("assert-owned");
    await source.click('[data-testid="copy"]');
    await waitForExpression(source, `document.querySelector('[data-testid="status"]').textContent`, "grid-copy:true");
    expect(JSON.parse(await native("inspect"))).toContain("public.utf8-plain-text");
    await target.click('[data-testid="paste"]');
    await waitForExpression(target, `JSON.parse(document.querySelector('[data-testid="values"]').textContent)[0]?.input`, "=E6*2");
    expect(await target.evaluate(`JSON.parse(document.querySelector('[data-testid="values"]').textContent)[0].value.value`)).toBe(6);
    expect(await target.evaluate(`JSON.parse(document.querySelector('[data-testid="cells"]').textContent).find(cell => cell.row === 5 && cell.col === 4)?.data.format.bold`)).toBe(true);
    await target.click('[data-testid="text-paste"]');
    await waitForExpression(target, `String(document.querySelector('[data-testid="external-text"]').value === ${JSON.stringify([marker, "3", "6"].join("\t"))})`, "true");

    await navigateEnglishSpreadsheet(legacy, `${origin}/tests/webview/fixtures/legacy-spreadsheet.html`); await waitForGridLayoutReady(legacy);
    await setSelection(legacy, 5, 3, 5, 3);
    await legacy.evaluate(`(() => {
      for (const operation of ['paste', 'copy']) {
        const button = document.createElement('button'); button.dataset.testid = 'native-' + operation; button.textContent = operation;
        button.style.cssText = 'position:fixed;top:0;left:' + (operation === 'paste' ? 0 : 100) + 'px;z-index:999999';
        button.onclick = () => {document.querySelector('[data-testid="grid-root"]').focus(); button.dataset.result = String(document.execCommand(operation));};
        document.body.append(button);
      }
    })()`);
    await legacy.click('[data-testid="native-paste"]');
    const legacyCell = `(async () => {const {getCellData, getActiveSheet} = await import('/src/test-utils/spreadsheet-test-commands.ts'); return getCellData(getActiveSheet().id, 5, 5);})()`;
    await waitForExpression(legacy, `(async () => (await ${legacyCell})?.input)()`, "=E6*2");
    expect(await legacy.evaluate(`(async () => (await ${legacyCell}).value.value)()`)).toBe(6);
    await setSelection(legacy, 5, 3, 5, 5);
    await native("assert-owned");
    await legacy.click('[data-testid="native-copy"]');
    await target.click('[data-testid="next-target"]');
    await target.click('[data-testid="paste"]');
    await waitForExpression(target, `JSON.parse(document.querySelector('[data-testid="values"]').textContent)[1]?.input`, "=B9*2");
    expect(await target.evaluate(`JSON.parse(document.querySelector('[data-testid="values"]').textContent)[1].value.value`)).toBe(6);
    console.info("System clipboard: checking native-first context paste");
    await bounded("Context paste click", target.click('[data-testid="context-paste"]'));
    await bounded("Context paste completion", waitForExpression(target, `document.querySelector('[data-testid="status"]').textContent`, "context-paste:done"));
    console.info("System clipboard: context paste completed");
    await waitForExpression(target, `JSON.parse(document.querySelector('[data-testid="values"]').textContent)[1]?.input`, "=B9*2");
    await captureFailure(target, "system-clipboard-rich-verified");
    } catch (error) {
      await bounded("Source failure capture", captureFailure(source, "system-clipboard-source-failure")).catch(() => {});
      await bounded("Target failure capture", captureFailure(target, "system-clipboard-target-failure")).catch(() => {});
      await bounded("Application failure capture", captureFailure(legacy, "system-clipboard-application-failure")).catch(() => {});
      throw error;
    }
  } finally {
    // Keep the recovery file if restoration fails, but always close our browser.
    let restored = false;
    try {
      if (snapshotSaved) console.info(`System clipboard: ${String(await native("restore")).trim()}`);
      restored = true;
    } finally {
      releaseServer?.stop(true);
      if (chrome) {
        const timeout = setTimeout(() => chrome?.kill("SIGKILL"), 5_000);
        try {chrome.kill(); await chrome.exited;} finally {clearTimeout(timeout);}
      }
      if (restored) await rm(temporary, {recursive: true, force: true});
    }
  }
}

test.skipIf(process.env.MSHEET_SYSTEM_CLIPBOARD_TESTS !== "1")(
  "transfers rich cells through the system clipboard between replacement and legacy pages",
  () => runSystemClipboardScenario("rich"), 90_000,
);
// Exercise the ordinary keyboard path with plain text written by a native host,
// independently of programmatic Paste permission prompts and rich HTML data.
// Defaults to visible Chrome in a temporary profile; WebKit remains an explicit
// diagnostic override via MSHEET_SYSTEM_CLIPBOARD_BROWSER=webkit.
test.skipIf(process.env.MSHEET_SYSTEM_CLIPBOARD_EXTERNAL !== "1")(
  "pastes native external text into the compiled app with undo/redo and reload",
  () => runSystemClipboardScenario("external"), 90_000,
);
