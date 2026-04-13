import { afterAll, beforeAll, expect, test } from "bun:test";
import { mkdir } from "node:fs/promises";
import { createServer } from "node:net";
import { resolve } from "node:path";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "../../src/engine/config";

const ROOT_DIR = resolve(import.meta.dir, "../..");
const HOST = "127.0.0.1";

let origin = "";
let devServer: Bun.Subprocess | null = null;
let devServerStdout = "";
let devServerStderr = "";
let devServerStdoutPromise: Promise<string> = Promise.resolve("");
let devServerStderrPromise: Promise<string> = Promise.resolve("");

function readProcessStream(stream: ReadableStream<Uint8Array> | null | undefined): Promise<string> {
  if (!stream) return Promise.resolve("");
  return new Response(stream).text();
}

function describeProcessFailure(): string {
  const output = [devServerStdout.trim(), devServerStderr.trim()]
    .filter(Boolean)
    .join("\n");

  return output ? `\n\nVite output:\n${output}` : "";
}

async function getAvailablePort(): Promise<number> {
  return await new Promise<number>((resolvePort, reject) => {
    const server = createServer();
    server.once("error", reject);
    server.listen(0, HOST, () => {
      const address = server.address();
      if (!address || typeof address === "string") {
        server.close();
        reject(new Error("Unable to determine an available port for the Bun WebView smoke test."));
        return;
      }

      const { port } = address;
      server.close((error) => {
        if (error) {
          reject(error);
          return;
        }

        resolvePort(port);
      });
    });
  });
}

async function waitForServer(url: string, timeoutMs: number = 15_000): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  let lastError: unknown = null;

  while (Date.now() < deadline) {
    try {
      const response = await fetch(url);
      if (response.ok) return;
      lastError = new Error(`Received ${response.status} from ${url}`);
    } catch (error) {
      lastError = error;
    }

    if (devServer && devServer.exitCode !== null) {
      devServerStdout = await readProcessStream(devServer.stdout);
      devServerStderr = await readProcessStream(devServer.stderr);
      throw new Error(`Vite exited before the app was ready.${describeProcessFailure()}`);
    }

    await Bun.sleep(100);
  }

  throw new Error(
    `Timed out waiting for ${url} to become available.${lastError ? ` Last error: ${String(lastError)}.` : ""}${describeProcessFailure()}`,
  );
}

async function evaluateString(view: Bun.WebView, expression: string): Promise<string> {
  const result = await view.evaluate(expression);
  return String(result ?? "");
}

async function waitForExpression(
  view: Bun.WebView,
  expression: string,
  expected: string,
  timeoutMs: number = 5_000,
): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  let actual = "";

  while (Date.now() < deadline) {
    actual = await evaluateString(view, expression);
    if (actual === expected) return;
    await Bun.sleep(50);
  }

  expect(actual).toBe(expected);
}

async function clickCell(view: Bun.WebView, row: number, col: number): Promise<void> {
  const pointJson = await evaluateString(
    view,
    `(() => {
      const grid = document.querySelector('[data-testid="grid-surface"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error("Missing grid surface");
      }

      const rect = grid.getBoundingClientRect();
      return JSON.stringify({
        x: Math.round(rect.left + ${(col * DEFAULT_COL_WIDTH) + 20}),
        y: Math.round(rect.top + ${(row * DEFAULT_ROW_HEIGHT) + 12}),
      });
    })()`,
  );
  const { x, y } = JSON.parse(pointJson) as { x: number; y: number };
  await view.click(x, y);
}

async function captureFailure(view: Bun.WebView, name: string): Promise<string> {
  const screenshot = await view.screenshot({ format: "png" });
  const path = resolve(ROOT_DIR, `.tmp/${name}.png`);
  await Bun.write(path, screenshot);
  return path;
}

beforeAll(async () => {
  const port = await getAvailablePort();
  origin = `http://${HOST}:${port}`;

  devServer = Bun.spawn({
    cmd: ["bun", "x", "vite", "--host", HOST, "--port", String(port), "--strictPort"],
    cwd: ROOT_DIR,
    stdout: "pipe",
    stderr: "pipe",
    env: {
      ...process.env,
      BROWSER: "none",
    },
  });

  devServerStdoutPromise = readProcessStream(devServer.stdout);
  devServerStderrPromise = readProcessStream(devServer.stderr);

  try {
    await waitForServer(origin);
  } catch (error) {
    devServer.kill();
    await devServer.exited;
    devServerStdout = await devServerStdoutPromise;
    devServerStderr = await devServerStderrPromise;
    throw error;
  }
});

afterAll(async () => {
  if (!devServer) return;
  devServer.kill();
  await devServer.exited;
  devServerStdout = await devServerStdoutPromise;
  devServerStderr = await devServerStderrPromise;
});

test("loads the spreadsheet and handles basic real-browser interactions", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab"]').length)`,
      "1",
    );

    await clickCell(view, 0, 1);
    await waitForExpression(
      view,
      `(document.querySelector('[data-testid="active-cell-label"]')?.textContent ?? '').trim()`,
      "B1",
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("42");
    await waitForExpression(
      view,
      `document.querySelector('textarea[aria-label="Formula bar"]')?.value ?? ''`,
      "42",
    );
    await view.click('button[title="Underline (Ctrl+U)"]');
    await view.click('button[title="Strikethrough"]');
    await view.evaluate(`(() => {
      const fontFamily = document.querySelector('select[aria-label="Font family"]');
      if (!(fontFamily instanceof HTMLSelectElement)) {
        throw new Error("Missing font family select");
      }

      fontFamily.value = "Georgia, serif";
      fontFamily.dispatchEvent(new Event("change", { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const format = data.sheets?.[sheetId]?.cells?.['0,1']?.format;
        return JSON.stringify({
          underline: !!format?.underline,
          strikethrough: !!format?.strikethrough,
          fontFamily: format?.fontFamily ?? null,
        });
      })()`,
      '{"underline":true,"strikethrough":true,"fontFamily":"Georgia, serif"}',
    );

    await clickCell(view, 0, 2);
    await waitForExpression(
      view,
      `(document.querySelector('[data-testid="active-cell-label"]')?.textContent ?? '').trim()`,
      "C1",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        return data.sheets?.[sheetId]?.cells?.['0,1']?.input ?? '';
      })()`,
      "42",
    );

    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).some((tab) => tab.textContent?.trim() === 'Sheet2'))`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-smoke-failure");
    throw new Error(
      `Bun WebView smoke test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
