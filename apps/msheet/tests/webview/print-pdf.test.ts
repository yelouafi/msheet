import { expect, test } from "bun:test";
import { mkdir, mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import {
  ensureWebviewTmpDir,
  getAvailablePort,
  origin,
  ROOT_DIR,
} from "./harness";

interface CdpMessage {
  error?: { code: number; message: string };
  id?: number;
  method?: string;
  params?: unknown;
  result?: unknown;
}

interface PreviewMarker {
  xMm: number;
  yMm: number;
}

interface PreviewGeometry {
  contentLeftMm: number;
  contentTopMm: number;
  markerQuarter: PreviewMarker;
  markerScaleX: PreviewMarker;
  markerScaleY: PreviewMarker;
  pageCount: number;
  paperHeightMm: number;
  paperWidthMm: number;
}

class CdpClient {
  private nextId = 1;
  private readonly listeners = new Map<string, Set<(params: unknown) => void>>();
  private readonly pending = new Map<number, {
    method: string;
    reject: (error: Error) => void;
    resolve: (value: unknown) => void;
    timeout: ReturnType<typeof setTimeout>;
  }>();

  private constructor(private readonly socket: WebSocket) {
    socket.addEventListener("message", (event) => {
      const message = JSON.parse(String(event.data)) as CdpMessage;
      if (message.id === undefined) {
        if (message.method) {
          for (const listener of this.listeners.get(message.method) ?? []) {
            listener(message.params);
          }
        }
        return;
      }
      const request = this.pending.get(message.id);
      if (!request) return;
      this.pending.delete(message.id);
      clearTimeout(request.timeout);
      if (message.error) {
        request.reject(new Error(`CDP ${message.error.code}: ${message.error.message}`));
      } else {
        request.resolve(message.result);
      }
    });
    socket.addEventListener("close", () => {
      for (const request of this.pending.values()) {
        clearTimeout(request.timeout);
        request.reject(new Error(
          `Chrome DevTools connection closed while waiting for ${request.method}`,
        ));
      }
      this.pending.clear();
    });
  }

  static async connect(url: string): Promise<CdpClient> {
    const socket = new WebSocket(url);
    await new Promise<void>((resolveOpen, reject) => {
      socket.addEventListener("open", () => resolveOpen(), { once: true });
      socket.addEventListener("error", () => reject(new Error("Unable to connect to Chrome DevTools")), {
        once: true,
      });
    });
    return new CdpClient(socket);
  }

  close(): void {
    this.socket.close();
  }

  on(method: string, listener: (params: unknown) => void): () => void {
    const listeners = this.listeners.get(method) ?? new Set();
    listeners.add(listener);
    this.listeners.set(method, listeners);
    return () => {
      listeners.delete(listener);
      if (listeners.size === 0) this.listeners.delete(method);
    };
  }

  send<T = unknown>(
    method: string,
    params: Record<string, unknown> = {},
    sessionId?: string,
  ): Promise<T> {
    const id = this.nextId;
    this.nextId += 1;
    return new Promise<T>((resolveRequest, reject) => {
      const timeout = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`Timed out waiting for Chrome DevTools ${method}`));
      }, 5_000);
      this.pending.set(id, {
        method,
        reject,
        resolve: (value) => resolveRequest(value as T),
        timeout,
      });
      this.socket.send(JSON.stringify({
        id,
        method,
        params,
        ...(sessionId ? { sessionId } : {}),
      }));
    });
  }

  async evaluate<T>(expression: string, sessionId?: string): Promise<T> {
    const result = await this.send<{
      exceptionDetails?: { text?: string };
      result: { description?: string; value?: T };
    }>("Runtime.evaluate", {
      awaitPromise: true,
      expression,
      returnByValue: true,
    }, sessionId);
    if (result.exceptionDetails) {
      throw new Error(
        result.result.description
        ?? result.exceptionDetails.text
        ?? "Chrome evaluation failed",
      );
    }
    return result.result.value as T;
  }
}

async function createPageSession(
  browserClient: CdpClient,
  url: string,
): Promise<CdpTargetSession> {
  let lastError: unknown = null;
  for (let attempt = 0; attempt < 3; attempt += 1) {
    const pageTarget = await browserClient.send<{ targetId: string }>(
      "Target.createTarget",
      { url },
    );
    const attachedTarget = await browserClient.send<{ sessionId: string }>(
      "Target.attachToTarget",
      { targetId: pageTarget.targetId },
    );
    const session = new CdpTargetSession(browserClient, attachedTarget.sessionId);
    try {
      await session.send("Page.enable");
      await session.send("Runtime.enable");
      return session;
    } catch (error) {
      lastError = error;
      session.close();
      await browserClient.send("Target.closeTarget", {
        targetId: pageTarget.targetId,
      }).catch(() => undefined);
    }
  }
  throw new Error(`Unable to initialize a Chrome page session: ${String(lastError)}`);
}

class CdpTargetSession {
  private nextId = 1;
  private readonly pending = new Map<number, {
    reject: (error: Error) => void;
    resolve: (value: unknown) => void;
    timeout: ReturnType<typeof setTimeout>;
  }>();
  private readonly unsubscribe: () => void;

  constructor(
    private readonly client: CdpClient,
    private readonly sessionId: string,
  ) {
    this.unsubscribe = client.on("Target.receivedMessageFromTarget", (rawParams) => {
      const params = rawParams as { message?: string; sessionId?: string };
      if (params.sessionId !== this.sessionId || !params.message) return;
      const message = JSON.parse(params.message) as CdpMessage;
      if (message.id === undefined) return;
      const request = this.pending.get(message.id);
      if (!request) return;
      this.pending.delete(message.id);
      clearTimeout(request.timeout);
      if (message.error) {
        request.reject(new Error(`CDP ${message.error.code}: ${message.error.message}`));
      } else {
        request.resolve(message.result);
      }
    });
  }

  close(): void {
    this.unsubscribe();
    for (const request of this.pending.values()) {
      clearTimeout(request.timeout);
      request.reject(new Error("Chrome DevTools target session closed"));
    }
    this.pending.clear();
  }

  async send<T = unknown>(method: string, params: Record<string, unknown> = {}): Promise<T> {
    const id = this.nextId;
    this.nextId += 1;
    const response = new Promise<T>((resolveRequest, reject) => {
      const timeout = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`Timed out waiting for Chrome DevTools ${method}`));
      }, 5_000);
      this.pending.set(id, {
        reject,
        resolve: (value) => resolveRequest(value as T),
        timeout,
      });
    });
    try {
      await this.client.send("Target.sendMessageToTarget", {
        message: JSON.stringify({ id, method, params }),
        sessionId: this.sessionId,
      });
    } catch (error) {
      const request = this.pending.get(id);
      if (request) {
        this.pending.delete(id);
        clearTimeout(request.timeout);
        request.reject(error instanceof Error ? error : new Error(String(error)));
      }
    }
    return response;
  }

  async evaluate<T>(expression: string): Promise<T> {
    const result = await this.send<{
      exceptionDetails?: { text?: string };
      result: { description?: string; value?: T };
    }>("Runtime.evaluate", {
      awaitPromise: true,
      expression,
      returnByValue: true,
    });
    if (result.exceptionDetails) {
      throw new Error(
        result.result.description
        ?? result.exceptionDetails.text
        ?? "Chrome evaluation failed",
      );
    }
    return result.result.value as T;
  }
}

async function waitForChromeTarget(
  port: number,
  process: { exitCode: number | null },
  stderr: Promise<string>,
): Promise<{
  browserWebSocketDebuggerUrl: string;
}> {
  const deadline = Date.now() + 10_000;
  let lastError: unknown = null;
  while (Date.now() < deadline) {
    try {
      const response = await fetch(`http://127.0.0.1:${port}/json/list`);
      if (response.ok) {
        const versionResponse = await fetch(`http://127.0.0.1:${port}/json/version`);
        const version = versionResponse.ok
          ? await versionResponse.json() as { webSocketDebuggerUrl?: string }
          : {};
        await response.body?.cancel();
        if (version.webSocketDebuggerUrl) {
          return { browserWebSocketDebuggerUrl: version.webSocketDebuggerUrl };
        }
      }
    } catch (error) {
      lastError = error;
    }
    if (process.exitCode !== null) {
      throw new Error(`Chrome exited before DevTools was ready:\n${await stderr}`);
    }
    await Bun.sleep(50);
  }
  throw new Error(`Chrome did not expose a page target on port ${port}: ${String(lastError)}`);
}

async function waitForEvaluation(
  client: Pick<CdpTargetSession, "evaluate">,
  expression: string,
  expected: unknown,
  timeoutMs = 10_000,
): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  let actual: unknown;
  while (Date.now() < deadline) {
    try {
      actual = await client.evaluate(expression);
      if (actual === expected) return;
    } catch {
      // Navigation can temporarily invalidate the JavaScript execution context.
    }
    await Bun.sleep(50);
  }
  expect(actual).toBe(expected);
}

async function runCommand(command: string[]): Promise<string> {
  const process = Bun.spawn({
    cmd: command,
    cwd: ROOT_DIR,
    stderr: "pipe",
    stdout: "pipe",
  });
  const stdoutPromise = new Response(process.stdout).text();
  const stderrPromise = new Response(process.stderr).text();
  const exitCode = await process.exited;
  const [stdout, stderr] = await Promise.all([stdoutPromise, stderrPromise]);
  if (exitCode !== 0) {
    throw new Error(`${command.join(" ")} failed (${exitCode}): ${stderr || stdout}`);
  }
  return stdout;
}

function findExecutable(candidates: Array<string | undefined>, label: string): string {
  for (const candidate of candidates) {
    if (candidate && Bun.file(candidate).size > 0) return candidate;
  }
  throw new Error(`${label} is required for the real print/PDF regression test.`);
}

function parsePdfInfo(output: string): { heightPt: number; pages: number; widthPt: number } {
  const pages = Number(output.match(/^Pages:\s+(\d+)/m)?.[1]);
  const pageSize = output.match(/^Page size:\s+([\d.]+) x ([\d.]+) pts/m);
  if (!Number.isFinite(pages) || !pageSize) {
    throw new Error(`Unable to parse pdfinfo output:\n${output}`);
  }
  return {
    heightPt: Number(pageSize[2]),
    pages,
    widthPt: Number(pageSize[1]),
  };
}

function findWordPosition(bboxHtml: string, word: string): PreviewMarker {
  const escaped = word.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = bboxHtml.match(new RegExp(
    `<word xMin="([\\d.]+)" yMin="([\\d.]+)"[^>]*>${escaped}</word>`,
  ));
  if (!match) throw new Error(`Unable to find ${word} in PDF bounding boxes.`);
  return {
    xMm: Number(match[1]) * 25.4 / 72,
    yMm: Number(match[2]) * 25.4 / 72,
  };
}

async function findRenderedGridOrigin(ppmPath: string): Promise<PreviewMarker> {
  const bytes = new Uint8Array(await Bun.file(ppmPath).arrayBuffer());
  let offset = 0;
  const readToken = (): string => {
    while (offset < bytes.length) {
      if (bytes[offset] === 35) {
        while (offset < bytes.length && bytes[offset] !== 10) offset += 1;
      } else if ((bytes[offset] ?? 0) <= 32) {
        offset += 1;
      } else {
        break;
      }
    }
    const start = offset;
    while (offset < bytes.length && (bytes[offset] ?? 0) > 32) offset += 1;
    return new TextDecoder().decode(bytes.subarray(start, offset));
  };
  if (readToken() !== "P6") throw new Error("Expected a binary PPM print render.");
  const width = Number(readToken());
  const height = Number(readToken());
  if (readToken() !== "255") throw new Error("Expected an 8-bit PPM print render.");
  while (offset < bytes.length && (bytes[offset] ?? 0) <= 32) offset += 1;

  const rowCounts = new Uint32Array(height);
  const columnCounts = new Uint32Array(width);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const pixel = offset + ((y * width + x) * 3);
      if (
        (bytes[pixel] ?? 255) < 230
        || (bytes[pixel + 1] ?? 255) < 230
        || (bytes[pixel + 2] ?? 255) < 230
      ) {
        rowCounts[y] += 1;
        columnCounts[x] += 1;
      }
    }
  }
  const x = columnCounts.findIndex((count) => count > 20);
  const y = rowCounts.findIndex((count) => count > 80);
  if (x < 0 || y < 0) throw new Error("Unable to locate grid lines in the PDF render.");
  return {
    xMm: x * 25.4 / 72,
    yMm: y * 25.4 / 72,
  };
}

test("matches preview page geometry in real Chrome PDF output", async () => {
  await ensureWebviewTmpDir();
  const pdfDirectory = resolve(ROOT_DIR, ".tmp/pdfs");
  await mkdir(pdfDirectory, { recursive: true });
  const pdfPath = join(pdfDirectory, "print-output-parity.pdf");
  const bboxPath = join(pdfDirectory, "print-output-parity-bbox.html");
  const pngPrefix = join(pdfDirectory, "print-output-parity-page");
  const ppmPrefix = join(pdfDirectory, "print-output-parity-grid");
  const chrome = findExecutable([
    process.env.MSHEET_CHROME_PATH,
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/usr/bin/google-chrome",
    "/usr/bin/chromium",
  ], "Google Chrome or Chromium");
  const pdfinfo = findExecutable([
    Bun.which("pdfinfo") ?? undefined,
    "/opt/homebrew/bin/pdfinfo",
  ], "pdfinfo");
  const pdftotext = findExecutable([
    Bun.which("pdftotext") ?? undefined,
    "/opt/homebrew/bin/pdftotext",
  ], "pdftotext");
  const pdftoppm = findExecutable([
    Bun.which("pdftoppm") ?? undefined,
    "/opt/homebrew/bin/pdftoppm",
  ], "pdftoppm");
  const profileDirectory = await mkdtemp(join(tmpdir(), "msheet-print-pdf-"));
  const debuggingPort = await getAvailablePort();
  const chromeFlags = [
    "--headless=new",
    "--disable-gpu",
    "--no-first-run",
    "--no-pdf-header-footer",
    "--remote-allow-origins=*",
    `--remote-debugging-port=${debuggingPort}`,
    `--user-data-dir=${profileDirectory}`,
    origin,
  ];
  const chromeAppEnd = chrome.indexOf(".app/");
  const chromeCommand = process.platform === "darwin" && chromeAppEnd >= 0
    ? [
        "/usr/bin/open",
        "-n",
        "-W",
        chrome.slice(0, chromeAppEnd + ".app".length),
        "--args",
        ...chromeFlags,
      ]
    : [chrome, ...chromeFlags];
  const chromeProcess = Bun.spawn({
    cmd: chromeCommand,
    cwd: ROOT_DIR,
    stderr: "pipe",
    stdout: "ignore",
  });
  const chromeStderr = new Response(chromeProcess.stderr).text();
  let client: CdpTargetSession | null = null;
  let browserClient: CdpClient | null = null;

  try {
    const target = await waitForChromeTarget(debuggingPort, chromeProcess, chromeStderr);
    browserClient = await CdpClient.connect(target.browserWebSocketDebuggerUrl);
    client = await createPageSession(browserClient, origin);
    await client.send("Page.navigate", { url: origin });
    await waitForEvaluation(client, "document.title", "msheet");
    await client.evaluate(`(() => {
      localStorage.removeItem('msheet-data');
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
      return true;
    })()`);
    await client.send("Page.reload");
    await waitForEvaluation(
      client,
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );

    await client.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const session = binding.getSpreadsheetSessionRuntimeBinding().session;
      [
        ['Quarter', 'Value', 'ScaleMarkerX'],
        ['Q1', '1250', ''],
        ['ScaleMarkerY', '', ''],
        ['SecondPage', '', ''],
        ['Q2', '1500', ''],
        ['EndMarker', '', ''],
      ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
        if (value) commands.setCellInput(rowIndex, colIndex, value);
      }));
      commands.setSelection({ row: 0, col: 0 }, { row: 5, col: 2 });
      session.printing.updateActiveSheetSettings({
        orientation: 'portrait',
        paperSize: { kind: 'preset', id: 'a4' },
        margins: {
          kind: 'custom',
          topMm: 14,
          rightMm: 16,
          bottomMm: 18,
          leftMm: 12,
        },
        scaling: { kind: 'percentage', percentage: 75 },
        printGridlines: true,
        printHeadings: false,
      });
      session.printing.setPrintAreaFromSelection();
      session.printing.addManualPageBreak('row', 3);
      commands.setCellInput(20, 10, 'SHOULD_NOT_PRINT');
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p',
        ctrlKey: !navigator.platform.toLowerCase().includes('mac'),
        metaKey: navigator.platform.toLowerCase().includes('mac'),
        bubbles: true,
        cancelable: true,
      }));
      await new Promise((resolveFrame) => requestAnimationFrame(() => {
        requestAnimationFrame(resolveFrame);
      }));
      return true;
    })()`);
    await waitForEvaluation(
      client,
      `String(document.querySelectorAll('[data-testid="print-preview-page"]').length)`,
      "2",
    );
    const preview = await client.evaluate<PreviewGeometry>(`(() => {
      const pages = Array.from(document.querySelectorAll('[data-testid="print-preview-page"]'));
      const page = pages[0];
      if (!(page instanceof HTMLElement)) throw new Error('Missing first preview page');
      const pageRect = page.getBoundingClientRect();
      const paperWidthMm = Number(page.dataset.paperWidthMm);
      const paperHeightMm = Number(page.dataset.paperHeightMm);
      const marker = (text) => {
        const span = Array.from(page.querySelectorAll('[data-testid="print-cell-text"] span'))
          .find((entry) => entry.textContent?.trim() === text);
        if (!(span instanceof HTMLElement)) throw new Error('Missing preview marker: ' + text);
        const rect = span.getBoundingClientRect();
        return {
          xMm: (rect.left - pageRect.left) * paperWidthMm / pageRect.width,
          yMm: (rect.top - pageRect.top) * paperHeightMm / pageRect.height,
        };
      };
      return {
        contentLeftMm: Number(page.dataset.contentLeftMm),
        contentTopMm: Number(page.dataset.contentTopMm),
        markerQuarter: marker('Quarter'),
        markerScaleX: marker('ScaleMarkerX'),
        markerScaleY: marker('ScaleMarkerY'),
        pageCount: pages.length,
        paperHeightMm,
        paperWidthMm,
      };
    })()`);
    expect(preview).toMatchObject({
      contentLeftMm: 12,
      contentTopMm: 14,
      pageCount: 2,
      paperHeightMm: 297,
      paperWidthMm: 210,
    });

    await client.evaluate(`Promise.race([
      document.fonts.ready,
      new Promise((resolveReady) => setTimeout(resolveReady, 2000)),
    ]).then(() => true)`);
    const pdf = await client.send<{ data: string }>("Page.printToPDF", {
      displayHeaderFooter: false,
      preferCSSPageSize: true,
      printBackground: true,
      transferMode: "ReturnAsBase64",
    });
    await Bun.write(pdfPath, Buffer.from(pdf.data, "base64"));

    const info = parsePdfInfo(await runCommand([pdfinfo, "-box", pdfPath]));
    expect(info.pages).toBe(preview.pageCount);
    expect(info.widthPt * 25.4 / 72).toBeCloseTo(preview.paperWidthMm, 0);
    expect(info.heightPt * 25.4 / 72).toBeCloseTo(preview.paperHeightMm, 0);

    await runCommand([pdftotext, "-bbox-layout", pdfPath, bboxPath]);
    const bboxHtml = await Bun.file(bboxPath).text();
    const pdfQuarter = findWordPosition(bboxHtml, "Quarter");
    const pdfScaleX = findWordPosition(bboxHtml, "ScaleMarkerX");
    const pdfScaleY = findWordPosition(bboxHtml, "ScaleMarkerY");
    expect(pdfQuarter.xMm).toBeGreaterThanOrEqual(preview.contentLeftMm);
    expect(pdfQuarter.xMm).toBeCloseTo(preview.markerQuarter.xMm, 0);
    expect(pdfScaleX.xMm - pdfQuarter.xMm)
      .toBeCloseTo(preview.markerScaleX.xMm - preview.markerQuarter.xMm, 0);
    expect(pdfScaleY.yMm - pdfQuarter.yMm)
      .toBeCloseTo(preview.markerScaleY.yMm - preview.markerQuarter.yMm, 0);

    await runCommand([
      pdftoppm,
      "-r",
      "72",
      "-f",
      "1",
      "-l",
      "1",
      "-singlefile",
      pdfPath,
      ppmPrefix,
    ]);
    const renderedGridOrigin = await findRenderedGridOrigin(`${ppmPrefix}.ppm`);
    expect(renderedGridOrigin.xMm).toBeCloseTo(preview.contentLeftMm, 0);
    expect(renderedGridOrigin.yMm).toBeCloseTo(preview.contentTopMm, 0);

    const firstPageText = await runCommand([pdftotext, "-f", "1", "-l", "1", pdfPath, "-"]);
    const secondPageText = await runCommand([pdftotext, "-f", "2", "-l", "2", pdfPath, "-"]);
    expect(firstPageText).toContain("Quarter");
    expect(firstPageText).not.toContain("SecondPage");
    expect(secondPageText).toContain("SecondPage");
    expect(`${firstPageText}\n${secondPageText}`).not.toContain("SHOULD_NOT_PRINT");

    await runCommand([
      pdftoppm,
      "-png",
      "-r",
      "96",
      "-f",
      "1",
      "-l",
      "1",
      "-singlefile",
      pdfPath,
      pngPrefix,
    ]);
    expect(await Bun.file(`${pngPrefix}.png`).exists()).toBe(true);
  } finally {
    client?.close();
    await browserClient?.send("Browser.close").catch(() => undefined);
    browserClient?.close();
    chromeProcess.kill();
    await chromeProcess.exited;
    await rm(profileDirectory, { force: true, recursive: true });
  }
}, 30_000);
