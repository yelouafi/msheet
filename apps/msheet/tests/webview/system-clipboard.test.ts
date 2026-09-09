import {expect, test} from "bun:test";
import {mkdtemp, rm} from "node:fs/promises";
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
  const createView = (label: string) => new Proxy(new Bun.WebView({width: 1100, height: 760, dataStore: "ephemeral"}), {
    get(view, property) {
      const value = Reflect.get(view, property, view);
      return typeof value === "function" ? (...args: unknown[]) => bounded(`${label}.${String(property)}`, Promise.resolve(Reflect.apply(value, view, args))) : value;
    },
  });
  try {
    await run("compile helper", ["swiftc", join(import.meta.dir, "fixtures/system-clipboard.swift"), "-o", executable], 20_000);
    await native("save"); snapshotSaved = true;
    await using source = createView("source");
    await using target = createView("target");
    await using legacy = createView("legacy");
    try {
    await source.navigate(`${origin}/tests/webview/fixtures/system-clipboard.html?role=source&marker=${marker}`);
    await target.navigate(`${origin}/tests/webview/fixtures/system-clipboard.html?role=target&marker=${marker}`);
    for (const view of [source, target]) await waitForExpression(view, `document.querySelector('[data-testid="status"]')?.textContent`, "ready");
    if (scenario === "external") {
      await native("assert-owned");
      await source.click('[data-testid="text-copy"]');
      await target.click('[data-testid="next-target"]');
      await target.click('[data-testid="paste"]');
      await waitForExpression(target, `JSON.parse(document.querySelector('[data-testid="values"]').textContent)[1]?.input`, "=B9+4");
      expect(await target.evaluate(`JSON.parse(document.querySelector('[data-testid="values"]').textContent)[1].value.value`)).toBe(9);
      await captureFailure(target, "system-clipboard-external-verified");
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

    await navigateEnglishSpreadsheet(legacy); await waitForGridLayoutReady(legacy);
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
      throw error;
    }
  } finally {
    // Keep the recovery file if restoration itself fails.
    if (snapshotSaved) await native("restore");
    await rm(temporary, {recursive: true, force: true});
  }
}

test.skipIf(process.env.MSHEET_SYSTEM_CLIPBOARD_TESTS !== "1")(
  "transfers rich cells through the system clipboard between replacement and legacy pages",
  () => runSystemClipboardScenario("rich"), 90_000,
);
// Plain external clipboard data can require a visible WebKit paste-permission
// interaction. Keep this separately runnable so the rich path has independent
// evidence; it must still be verified before the external-paste gate is closed.
test.skipIf(process.env.MSHEET_SYSTEM_CLIPBOARD_EXTERNAL !== "1")(
  "pastes ordinary external text through the system clipboard",
  () => runSystemClipboardScenario("external"), 90_000,
);
