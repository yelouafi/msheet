import { afterAll, beforeAll, expect } from "bun:test";
import { mkdir } from "node:fs/promises";
import { createServer } from "node:net";
import { resolve } from "node:path";
export const ROOT_DIR = resolve(import.meta.dir, "../..");
const HOST = "127.0.0.1";

export let origin = "";
let devServer: Bun.Subprocess | null = null;
let devServerStdout = "";
let devServerStderr = "";
let devServerStdoutPromise: Promise<string> = Promise.resolve("");
let devServerStderrPromise: Promise<string> = Promise.resolve("");

async function readProcessStream(stream: ReadableStream<Uint8Array> | null | undefined, onOutput?: (output: string) => void): Promise<string> {
  if (!stream) return "";
  const reader = stream.getReader(), decoder = new TextDecoder();
  let output = "";
  try {
    while (true) {
      const next = await reader.read();
      output += decoder.decode(next.value, {stream: !next.done});
      onOutput?.(output);
      if (next.done) return output;
    }
  } finally {reader.releaseLock();}
}

function describeProcessFailure(): string {
  const output = [devServerStdout.trim(), devServerStderr.trim()]
    .filter(Boolean)
    .join("\n");

  return output ? `\n\nVite output:\n${output}` : "";
}

export async function getAvailablePort(): Promise<number> {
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
      devServerStdout = await devServerStdoutPromise;
      devServerStderr = await devServerStderrPromise;
      throw new Error(`Vite exited before the app was ready.${describeProcessFailure()}`);
    }

    await Bun.sleep(100);
  }

  throw new Error(
    `Timed out waiting for ${url} to become available.${lastError ? ` Last error: ${String(lastError)}.` : ""}${describeProcessFailure()}`,
  );
}

export async function evaluateString(view: Bun.WebView, expression: string): Promise<string> {
  const result = await view.evaluate(expression);
  return String(result ?? "");
}

export async function waitForExpression(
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

export async function waitForGridKeyboardClipboardReady(
  view: Bun.WebView,
  timeoutMs: number = 5_000,
): Promise<void> {
  await waitForExpression(
    view,
    `(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) return "false";

      grid.focus();
      const event = new KeyboardEvent("keydown", {
        key: "Escape",
        code: "Escape",
        bubbles: true,
        cancelable: true,
      });
      grid.dispatchEvent(event);
      return String(event.defaultPrevented);
    })()`,
    "true",
    timeoutMs,
  );
}

export async function navigateEnglishSpreadsheet(view: Bun.WebView, url = origin): Promise<void> {
  await view.navigate(url);
  await waitForExpression(view, "document.title", "msheet");
  await clearSpreadsheetStorage(view);
  await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
    })()`);
  await view.navigate(url);
  await waitForExpression(view, "document.title", "msheet");
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
    "true",
  );
  await waitForGridKeyboardClipboardReady(view);
}

export async function clearSpreadsheetStorage(view: Bun.WebView): Promise<void> {
  await view.evaluate(`(async () => {
      localStorage.removeItem('msheet-data');
      localStorage.removeItem('msheet-ui-settings');
      localStorage.removeItem('msheet-workbook-library');
      if (typeof indexedDB === 'undefined') return;
      await new Promise((resolve, reject) => {
        const request = indexedDB.deleteDatabase('msheet-workbook-library');
        request.onerror = () => reject(
          request.error ?? new Error('Unable to clear spreadsheet IndexedDB storage.'),
        );
        request.onsuccess = () => resolve();
      });
    })()`);
}

export async function pressKey(view: Bun.WebView, key: string): Promise<void> {
  const activeTestId = await evaluateString(
    view,
    `document.activeElement?.getAttribute('data-testid') ?? ''`,
  );
  if (activeTestId === "grid-root") {
    await waitForGridKeyboardClipboardReady(view);
  }

  await view.evaluate(`(() => {
      const target = document.activeElement;
      if (!(target instanceof HTMLElement)) {
        throw new Error("Missing active element for key press");
      }

      const init = {
        key: ${JSON.stringify(key)},
        code: ${JSON.stringify(key === "Enter" ? "Enter" : key)},
        bubbles: true,
        cancelable: true,
      };

      target.dispatchEvent(new KeyboardEvent("keydown", init));
      target.dispatchEvent(new KeyboardEvent("keyup", init));
    })()`);
}

export async function captureFailure(view: Bun.WebView, name: string): Promise<string> {
  const diagnostics = await view.evaluate(`JSON.stringify({url: location.href, readyState: document.readyState, capturedAt: performance.now(),
    title: document.title, body: document.body.innerHTML,
    workers: window.__workbookWorkerDiagnostics,
    marks: performance.getEntriesByType('mark').map(entry => ({name: entry.name, startTime: entry.startTime})),
    resources: performance.getEntriesByType('resource').map(entry => ({name: entry.name, startTime: entry.startTime,
      duration: entry.duration, responseStatus: entry.responseStatus, transferSize: entry.transferSize}))}, null, 2)`);
  await Bun.write(resolve(ROOT_DIR, `.tmp/${name}.json`), JSON.stringify({...JSON.parse(String(diagnostics)),
    server: {stdout: devServerStdout, stderr: devServerStderr}}, null, 2));
  const screenshot = await view.screenshot({ format: "png" });
  const path = resolve(ROOT_DIR, `.tmp/${name}.png`);
  await Bun.write(path, screenshot);
  return path;
}

export async function trackWorkbookWorkers(view: Bun.WebView): Promise<void> {
  await view.evaluate(`(() => {
    if (window.__workbookWorkerDiagnostics) return;
    const NativeWorker = window.Worker, records = window.__workbookWorkerDiagnostics = [];
    window.Worker = class extends NativeWorker {
      constructor(...args) {
        super(...args);
        this.record = {name: args[1]?.name, url: String(args[0]), started: performance.now(), events: []};
        records.push(this.record);
        this.addEventListener('message', event => this.record.events.push({at: performance.now(), status: event.data?.status, ok: event.data?.response?.ok}));
        this.addEventListener('error', event => this.record.events.push({at: performance.now(), error: event.message}));
        this.addEventListener('messageerror', () => this.record.events.push({at: performance.now(), error: 'messageerror'}));
      }
      postMessage(...args) {this.record.events.push({at: performance.now(), sent: true}); return super.postMessage(...args);}
      terminate() {this.record.events.push({at: performance.now(), terminated: true}); return super.terminate();}
    };
  })()`);
}

export async function ensureWebviewTmpDir(): Promise<void> {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });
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

  devServerStdoutPromise = readProcessStream(devServer.stdout, output => {devServerStdout = output;});
  devServerStderrPromise = readProcessStream(devServer.stderr, output => {devServerStderr = output;});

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
