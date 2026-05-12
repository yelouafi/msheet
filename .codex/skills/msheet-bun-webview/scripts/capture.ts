#!/usr/bin/env bun

import { mkdir } from "node:fs/promises";
import { createServer } from "node:net";
import { dirname, resolve } from "node:path";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "../../../../apps/msheet/src/ui/layout/grid-constants";

const ROOT_DIR = resolve(import.meta.dir, "../../../../");
const APP_DIR = resolve(ROOT_DIR, "apps/msheet");
const HOST = "127.0.0.1";

interface Options {
  clickCells: Array<{ row: number; col: number }>;
  clicks: string[];
  delay: number;
  dev: boolean;
  evals: string[];
  height: number;
  out: string;
  url: string | null;
  width: number;
}

function printHelp(): void {
  console.log(`Usage:
  bun ./.codex/skills/msheet-bun-webview/scripts/capture.ts [options]

Options:
  --dev                   Start Vite on a free local port before capture
  --url <url>             Use an existing app URL (default: http://127.0.0.1:5180)
  --out <path>            Output screenshot path (default: .tmp/msheet-webview.png)
  --delay <ms>            Wait before capture (default: 250)
  --width <px>            Viewport width (default: 1440)
  --height <px>           Viewport height (default: 900)
  --click-cell <row,col>  Click a grid cell before capture; may be repeated
  --click <selector>      Click a CSS selector before capture; may be repeated
  --eval <expression>     Evaluate JavaScript before capture; may be repeated
  --help                  Show this help
`);
}

function parseCell(raw: string): { row: number; col: number } {
  const [rowString, colString] = raw.split(",");
  const row = Number.parseInt(rowString ?? "", 10);
  const col = Number.parseInt(colString ?? "", 10);

  if (!Number.isInteger(row) || row < 0 || !Number.isInteger(col) || col < 0) {
    throw new Error(`Invalid --click-cell value "${raw}". Expected row,col with zero-based integers.`);
  }

  return { row, col };
}

function parseIntegerOption(name: string, raw: string): number {
  const value = Number.parseInt(raw, 10);
  if (!Number.isInteger(value) || value < 0) {
    throw new Error(`Invalid ${name} value "${raw}". Expected a non-negative integer.`);
  }

  return value;
}

function parseArgs(argv: string[]): Options {
  const options: Options = {
    clickCells: [],
    clicks: [],
    delay: 250,
    dev: false,
    evals: [],
    height: 900,
    out: resolve(ROOT_DIR, ".tmp/msheet-webview.png"),
    url: null,
    width: 1440,
  };

  for (let index = 0; index < argv.length; index++) {
    const arg = argv[index];
    switch (arg) {
      case "--dev":
        options.dev = true;
        break;
      case "--url":
        index += 1;
        options.url = argv[index] ?? null;
        if (!options.url) {
          throw new Error("Missing value for --url.");
        }
        break;
      case "--out":
        index += 1;
        if (!argv[index]) {
          throw new Error("Missing value for --out.");
        }
        options.out = resolve(ROOT_DIR, argv[index]);
        break;
      case "--delay":
        index += 1;
        if (!argv[index]) {
          throw new Error("Missing value for --delay.");
        }
        options.delay = parseIntegerOption("--delay", argv[index]);
        break;
      case "--width":
        index += 1;
        if (!argv[index]) {
          throw new Error("Missing value for --width.");
        }
        options.width = parseIntegerOption("--width", argv[index]);
        break;
      case "--height":
        index += 1;
        if (!argv[index]) {
          throw new Error("Missing value for --height.");
        }
        options.height = parseIntegerOption("--height", argv[index]);
        break;
      case "--click-cell":
        index += 1;
        if (!argv[index]) {
          throw new Error("Missing value for --click-cell.");
        }
        options.clickCells.push(parseCell(argv[index]));
        break;
      case "--click":
        index += 1;
        if (!argv[index]) {
          throw new Error("Missing value for --click.");
        }
        options.clicks.push(argv[index]);
        break;
      case "--eval":
        index += 1;
        if (!argv[index]) {
          throw new Error("Missing value for --eval.");
        }
        options.evals.push(argv[index]);
        break;
      case "--help":
        printHelp();
        process.exit(0);
        break;
      default:
        throw new Error(`Unknown argument "${arg}". Use --help for usage.`);
    }
  }

  return options;
}

async function readProcessStream(stream: ReadableStream<Uint8Array> | null | undefined): Promise<string> {
  if (!stream) return "";
  return await new Response(stream).text();
}

async function getAvailablePort(): Promise<number> {
  return await new Promise<number>((resolvePort, reject) => {
    const server = createServer();
    server.once("error", reject);
    server.listen(0, HOST, () => {
      const address = server.address();
      if (!address || typeof address === "string") {
        server.close();
        reject(new Error("Unable to determine an available port for the Bun.WebView capture script."));
        return;
      }

      server.close((error) => {
        if (error) {
          reject(error);
          return;
        }

        resolvePort(address.port);
      });
    });
  });
}

async function waitForServer(url: string, child: Bun.Subprocess | null, timeoutMs: number = 15_000): Promise<void> {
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

    if (child && child.exitCode !== null) {
      const stdout = await readProcessStream(child.stdout);
      const stderr = await readProcessStream(child.stderr);
      const output = [stdout.trim(), stderr.trim()].filter(Boolean).join("\n");
      throw new Error(
        `Vite exited before ${url} became ready.${output ? `\n\nVite output:\n${output}` : ""}`,
      );
    }

    await Bun.sleep(100);
  }

  throw new Error(
    `Timed out waiting for ${url} to become available.${lastError ? ` Last error: ${String(lastError)}.` : ""}`,
  );
}

async function clickCell(view: Bun.WebView, row: number, col: number): Promise<void> {
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="grid-viewport-canvas"]');
    if (!(grid instanceof HTMLCanvasElement)) {
      throw new Error("Missing grid canvas");
    }

    const rect = grid.getBoundingClientRect();
    const clientX = Math.round(rect.left + ${ROW_HEADER_WIDTH} + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)});
    const clientY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)});
    const pointerInit = {
      bubbles: true,
      cancelable: true,
      clientX,
      clientY,
      button: 0,
      buttons: 1,
      pointerId: 1,
      pointerType: "mouse",
      isPrimary: true,
    };

    grid.dispatchEvent(new PointerEvent("pointerdown", pointerInit));
    document.dispatchEvent(new PointerEvent("pointerup", {
      ...pointerInit,
      buttons: 0,
    }));
  })()`);
}

async function main(): Promise<void> {
  const options = parseArgs(Bun.argv.slice(2));
  let devServer: Bun.Subprocess | null = null;
  let devServerStdoutPromise: Promise<string> = Promise.resolve("");
  let devServerStderrPromise: Promise<string> = Promise.resolve("");

  const url = options.dev
    ? `http://${HOST}:${await getAvailablePort()}`
    : (options.url ?? "http://127.0.0.1:5180");

  try {
    if (options.dev) {
      const port = new URL(url).port;
      devServer = Bun.spawn({
        cmd: ["bun", "x", "vite", "--host", HOST, "--port", port, "--strictPort"],
        cwd: APP_DIR,
        stdout: "pipe",
        stderr: "pipe",
        env: {
          ...process.env,
          BROWSER: "none",
        },
      });
      devServerStdoutPromise = readProcessStream(devServer.stdout);
      devServerStderrPromise = readProcessStream(devServer.stderr);
      await waitForServer(url, devServer);
    } else {
      await waitForServer(url, null, 5_000);
    }

    await mkdir(dirname(options.out), { recursive: true });

    await using view = new Bun.WebView({
      width: options.width,
      height: options.height,
      dataStore: "ephemeral",
    });

    await view.navigate(url);
    await Bun.sleep(150);

    for (const { row, col } of options.clickCells) {
      await clickCell(view, row, col);
      await Bun.sleep(75);
    }

    for (const selector of options.clicks) {
      await view.click(selector);
      await Bun.sleep(75);
    }

    for (const expression of options.evals) {
      await view.evaluate(expression);
      await Bun.sleep(50);
    }

    if (options.delay > 0) {
      await Bun.sleep(options.delay);
    }

    const screenshot = await view.screenshot({ format: "png" });
    await Bun.write(options.out, screenshot);
    const title = String(await view.evaluate("document.title"));

    console.log(`Captured ${options.out}`);
    console.log(`URL: ${url}`);
    console.log(`Title: ${title}`);
  } finally {
    if (devServer) {
      devServer.kill();
      await devServer.exited;
      await devServerStdoutPromise;
      await devServerStderrPromise;
    }
  }
}

await main();
