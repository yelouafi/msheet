import { afterAll, beforeAll, expect, test } from "bun:test";
import { mkdir } from "node:fs/promises";
import { createServer } from "node:net";
import { resolve } from "node:path";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";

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

async function waitForFormulaBarValue(
  view: Bun.WebView,
  expected: string,
  timeoutMs: number = 5_000,
): Promise<void> {
  await waitForExpression(
    view,
    `(() => {
      const input = document.querySelector('textarea[aria-label="Formula bar"]');
      return input instanceof HTMLTextAreaElement ? input.value : '';
    })()`,
    expected,
    timeoutMs,
  );
}

async function waitForActiveCellLabel(
  view: Bun.WebView,
  expected: string,
  timeoutMs: number = 5_000,
): Promise<void> {
  await waitForExpression(
    view,
    `(() => {
      const input = document.querySelector('[data-testid="active-cell-label"]');
      return input instanceof HTMLInputElement ? input.value : '';
    })()`,
    expected,
    timeoutMs,
  );
}

async function navigateEnglishSpreadsheet(view: Bun.WebView): Promise<void> {
  await view.navigate(origin);
  await waitForExpression(view, "document.title", "msheet");
  await view.evaluate(`(() => {
      localStorage.removeItem('msheet-data');
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
    })()`);
  await view.navigate(origin);
  await waitForExpression(view, "document.title", "msheet");
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
    "true",
  );
}

async function clearSpreadsheetStorage(view: Bun.WebView): Promise<void> {
  await view.evaluate(`(() => {
      localStorage.removeItem('msheet-data');
      localStorage.removeItem('msheet-ui-settings');
    })()`);
}

async function selectCellFromNameBox(view: Bun.WebView, label: string): Promise<void> {
  await view.evaluate(`(() => {
      const input = document.querySelector('input[data-testid="active-cell-label"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error("Missing name box");
      }

      input.focus();
      const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      descriptor?.set?.call(input, ${JSON.stringify(label)});
      input.dispatchEvent(new Event('input', { bubbles: true }));

      const init = {
        key: 'Enter',
        code: 'Enter',
        bubbles: true,
        cancelable: true,
      };
      input.dispatchEvent(new KeyboardEvent('keydown', init));
      input.dispatchEvent(new KeyboardEvent('keyup', init));
    })()`);
  await waitForActiveCellLabel(view, label);
}

async function pressKey(view: Bun.WebView, key: string): Promise<void> {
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

async function clickCell(view: Bun.WebView, row: number, col: number): Promise<void> {
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-surface"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error("Missing grid surface");
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)});
      const clientY = Math.round(rect.top + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)});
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

async function clickCellThroughHitTarget(view: Bun.WebView, row: number, col: number): Promise<void> {
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-surface"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error("Missing grid surface");
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)});
      const clientY = Math.round(rect.top + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)});
      const target = document.elementFromPoint(clientX, clientY);
      if (!(target instanceof Element)) {
        throw new Error(\`Missing hit target at \${clientX},\${clientY}\`);
      }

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

      target.dispatchEvent(new PointerEvent("pointerdown", pointerInit));
      document.dispatchEvent(new PointerEvent("pointerup", {
        ...pointerInit,
        buttons: 0,
      }));
    })()`);
}

async function setSelection(view: Bun.WebView, startRow: number, startCol: number, endRow: number, endCol: number): Promise<void> {
  await view.evaluate(`(async () => {
      const { useSpreadsheetStore } = await import("/src/store/spreadsheet-store.ts");
      useSpreadsheetStore.getState().setSelection(
        { row: ${startRow}, col: ${startCol} },
        { row: ${endRow}, col: ${endCol} },
      );
    })()`);
}

async function setActiveCellFromStore(view: Bun.WebView, row: number, col: number): Promise<void> {
  await view.evaluate(`(async () => {
      const { useSpreadsheetStore } = await import("/src/store/spreadsheet-store.ts");
      useSpreadsheetStore.getState().setActiveCell({ row: ${row}, col: ${col} });
    })()`);
}

async function setCellInputFromStore(
  view: Bun.WebView,
  row: number,
  col: number,
  input: string,
): Promise<void> {
  await view.evaluate(`(async () => {
      const { useSpreadsheetStore } = await import("/src/store/spreadsheet-store.ts");
      useSpreadsheetStore.getState().setCellInput(${row}, ${col}, ${JSON.stringify(input)});
    })()`);
}

interface ExpectedSelectionRange {
  start: { row: number; col: number };
  end: { row: number; col: number };
}

interface ExpectedSelection {
  activeCell: { row: number; col: number };
  ranges: ExpectedSelectionRange[];
}

async function waitForSelection(view: Bun.WebView, expected: ExpectedSelection): Promise<void> {
  await waitForExpression(
    view,
    `(async () => {
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const { selection } = useSpreadsheetStore.getState();
      return JSON.stringify({
        activeCell: selection.activeCell,
        ranges: selection.ranges,
      });
    })()`,
    JSON.stringify(expected),
  );
}

async function openGoToDialog(view: Bun.WebView): Promise<void> {
  await view.evaluate(`(() => {
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'F5',
        code: 'F5',
        bubbles: true,
        cancelable: true,
      }));
    })()`);
  await waitForExpression(
    view,
    `String(!!document.querySelector('form[aria-label="Go To"]'))`,
    "true",
  );
}

async function submitGoToTarget(view: Bun.WebView, target: string): Promise<void> {
  await openGoToDialog(view);
  await view.evaluate(`(() => {
      const input = document.querySelector('form[aria-label="Go To"] input');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing Go To reference input');
      }

      input.focus();
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
  await view.type(target);
  await view.evaluate(`(() => {
      const dialog = document.querySelector('form[aria-label="Go To"]');
      if (!(dialog instanceof HTMLFormElement)) {
        throw new Error('Missing Go To dialog');
      }

      const button = Array.from(dialog.querySelectorAll('button'))
        .find((candidate) => candidate.textContent?.trim() === 'OK');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Go To OK button');
      }

      button.click();
    })()`);
}

async function openGoToSpecialDialog(view: Bun.WebView): Promise<void> {
  await openGoToDialog(view);
  await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll('button'))
        .find((candidate) => candidate.textContent?.trim() === 'Special...');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Go To Special button');
      }

      button.click();
    })()`);
  await waitForExpression(
    view,
    `String(!!document.querySelector('form[aria-label="Go To Special"]'))`,
    "true",
  );
}

async function submitGoToSpecialKind(view: Bun.WebView, kind: string): Promise<void> {
  await openGoToSpecialDialog(view);
  await waitForExpression(
    view,
    `(() => {
      const input = document.querySelector('#go-to-special-${kind}');
      return String(input instanceof HTMLInputElement && !input.disabled);
    })()`,
    "true",
  );
  await view.click(`#go-to-special-${kind}`);
  await view.evaluate(`(() => {
      const dialog = document.querySelector('form[aria-label="Go To Special"]');
      if (!(dialog instanceof HTMLFormElement)) {
        throw new Error('Missing Go To Special dialog');
      }

      const button = Array.from(dialog.querySelectorAll('button'))
        .find((candidate) => candidate.textContent?.trim() === 'OK');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Go To Special OK button');
      }

      button.click();
    })()`);
}

async function submitGoToSpecialKindWithValueTypes(
  view: Bun.WebView,
  kind: string,
  valueTypes: string[],
): Promise<void> {
  await openGoToSpecialDialog(view);
  await waitForExpression(
    view,
    `(() => {
      const input = document.querySelector('#go-to-special-${kind}');
      return String(input instanceof HTMLInputElement && !input.disabled);
    })()`,
    "true",
  );
  await view.click(`#go-to-special-${kind}`);
  await waitForExpression(
    view,
    `String(!!document.querySelector('#go-to-special-${kind}-numbers'))`,
    "true",
  );
  await view.evaluate(`(() => {
      const wanted = new Set(${JSON.stringify(valueTypes)});
      const valueTypes = ['numbers', 'text', 'logicals', 'errors'];
      for (const valueType of valueTypes) {
        const input = document.querySelector(\`#go-to-special-${kind}-\${valueType}\`);
        if (!(input instanceof HTMLInputElement)) {
          throw new Error('Missing Go To Special value type: ' + valueType);
        }

        const shouldBeChecked = wanted.has(valueType);
        if (input.checked !== shouldBeChecked) {
          input.click();
        }
      }

      const dialog = document.querySelector('form[aria-label="Go To Special"]');
      if (!(dialog instanceof HTMLFormElement)) {
        throw new Error('Missing Go To Special dialog');
      }

      const button = Array.from(dialog.querySelectorAll('button'))
        .find((candidate) => candidate.textContent?.trim() === 'OK');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Go To Special OK button');
      }
      if (button.disabled) {
        throw new Error('Go To Special OK button should be enabled');
      }

      button.click();
    })()`);
}

async function waitForGoToError(view: Bun.WebView, message: string): Promise<void> {
  await waitForExpression(
    view,
    `(() => {
      const dialog = document.querySelector('form[aria-label="Go To"]');
      const error = dialog?.querySelector('p');
      return error?.textContent?.trim() ?? '';
    })()`,
    message,
  );
}

async function rightClickCell(view: Bun.WebView, row: number, col: number): Promise<void> {
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-surface"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error("Missing grid surface");
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)});
      const clientY = Math.round(rect.top + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)});
      grid.dispatchEvent(new MouseEvent("contextmenu", {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
        button: 2,
        buttons: 2,
      }));
    })()`);
}

async function rightClickSelector(view: Bun.WebView, selector: string): Promise<void> {
  await view.evaluate(`((selector) => {
      const target = document.querySelector(selector);
      if (!(target instanceof HTMLElement)) {
        throw new Error(\`Missing target for selector: \${selector}\`);
      }

      const rect = target.getBoundingClientRect();
      const clientX = Math.round(rect.left + (rect.width / 2));
      const clientY = Math.round(rect.top + (rect.height / 2));
      target.dispatchEvent(new MouseEvent("contextmenu", {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
        button: 2,
        buttons: 2,
      }));
    })(${JSON.stringify(selector)})`);
}

async function rightClickActiveSelection(view: Bun.WebView): Promise<void> {
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-surface"]');
      const outline = document.querySelector('[data-testid="selection-outline"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error("Missing grid surface");
      }
      if (!(outline instanceof HTMLElement)) {
        throw new Error("Missing selection outline");
      }

      const rect = outline.getBoundingClientRect();
      const clientX = Math.round(rect.left + (rect.width / 2));
      const clientY = Math.round(rect.top + (rect.height / 2));
      grid.dispatchEvent(new MouseEvent("contextmenu", {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
        button: 2,
        buttons: 2,
      }));
    })()`);
}

async function hoverElement(view: Bun.WebView, selector: string): Promise<void> {
  await view.evaluate(`(() => {
      const element = document.querySelector(${JSON.stringify(selector)});
      if (!(element instanceof HTMLElement)) {
        throw new Error("Missing element for hover");
      }

      const rect = element.getBoundingClientRect();
      const clientX = Math.round(rect.left + (rect.width / 2));
      const clientY = Math.round(rect.top + (rect.height / 2));
      const init = {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
      };

      element.dispatchEvent(new MouseEvent("mouseenter", init));
      element.dispatchEvent(new MouseEvent("mouseover", init));
      element.dispatchEvent(new MouseEvent("mousemove", init));
    })()`);
}

async function doubleClickCell(view: Bun.WebView, row: number, col: number): Promise<void> {
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-surface"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error("Missing grid surface");
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)});
      const clientY = Math.round(rect.top + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)});
      grid.dispatchEvent(new MouseEvent("dblclick", {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
        button: 0,
      }));
    })()`);
}

async function clickSettingsButton(view: Bun.WebView): Promise<void> {
  await waitForExpression(
    view,
    `String(!!document.querySelector('button[aria-label="Settings"]'))`,
    "true",
  );

  await view.evaluate(`(() => {
      const button = document.querySelector('button[aria-label="Settings"]');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error("Missing settings button");
      }

      button.click();
    })()`);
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
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1",
    );
    await view.click('input[aria-label="Name box"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Name box",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Name box"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing name box input');
      }

      input.focus();
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await view.type("Sales");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "Sales",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const namedRange = data.namedRanges?.SALES;
        return namedRange ? JSON.stringify(namedRange) : '';
      })()`,
      '{"name":"Sales","sheetId":"sheet_1","start":{"row":0,"col":0},"end":{"row":0,"col":0}}',
    );
    await clickCell(view, 2, 2);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "C3",
    );
    await view.click('input[aria-label="Name box"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Name box",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Name box"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing name box input');
      }

      input.focus();
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await view.type("Sales");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "Sales",
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type("42");
    await waitForExpression(
      view,
      `document.querySelector('textarea[aria-label="Formula bar"]')?.value ?? ''`,
      "42",
    );
    await view.click('button[title="Underline (Ctrl+U)"]');
    await view.click('button[title="Strikethrough"]');
    await view.click('button[title="Increase font size"]');
    await view.click('[data-testid="font-family-button"]');
    await view.click('button[aria-label="Font family option: Georgia"]');
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const format = data.sheets?.[sheetId]?.cells?.['0,0']?.format;
        return JSON.stringify({
          underline: !!format?.underline,
          strikethrough: !!format?.strikethrough,
          fontFamily: format?.fontFamily ?? null,
          fontSize: format?.fontSize ?? null,
        });
      })()`,
      '{"underline":true,"strikethrough":true,"fontFamily":"Georgia, serif","fontSize":14}',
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

test("selects horizontally scrolled cells while the conditional format panel is open", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );

    await view.click('button[aria-label="Conditional formatting"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.scrollLeft = ${8 * DEFAULT_COL_WIDTH};
      grid.dispatchEvent(new Event('scroll', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        return grid instanceof HTMLElement ? String(grid.scrollLeft) : '';
      })()`,
      String(8 * DEFAULT_COL_WIDTH),
    );

    await clickCellThroughHitTarget(view, 0, 13);
    await waitForActiveCellLabel(view, "N1");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-conditional-format-panel-hit-test-failure");
    throw new Error(
      `Bun WebView conditional format panel hit-test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("navigates references and named ranges from Go To in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);

    await submitGoToTarget(view, "D5");
    await waitForSelection(view, {
      activeCell: { row: 4, col: 3 },
      ranges: [
        { start: { row: 4, col: 3 }, end: { row: 4, col: 3 } },
      ],
    });
    await waitForExpression(
      view,
      `String(!document.querySelector('form[aria-label="Go To"]'))`,
      "true",
    );

    await setSelection(view, 1, 1, 2, 2);
    await view.evaluate(`(async () => {
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const store = useSpreadsheetStore.getState();
      if (!store.defineNamedRange('Block')) {
        throw new Error('Unable to define Block named range');
      }
      store.setActiveCell({ row: 0, col: 0 });
    })()`);

    await submitGoToTarget(view, "block");
    await waitForSelection(view, {
      activeCell: { row: 1, col: 1 },
      ranges: [
        { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
      ],
    });
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-reference-failure");
    throw new Error(
      `Bun WebView Go To reference test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows Go To errors without moving the current selection in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  const initialSelection = {
    activeCell: { row: 1, col: 1 },
    ranges: [
      { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
    ],
  };

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setSelection(view, 1, 1, 2, 2);

    await submitGoToTarget(view, "A999999");
    await waitForGoToError(view, "That reference is not valid for this workbook.");
    await waitForSelection(view, initialSelection);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('form[aria-label="Go To"] input');
        return String(input instanceof HTMLInputElement && input.getAttribute('aria-invalid') === 'true');
      })()`,
      "true",
    );

    await submitGoToTarget(view, "MissingName");
    await waitForGoToError(view, "No matching reference or named range.");
    await waitForSelection(view, initialSelection);

    await submitGoToSpecialKind(view, "formulas");
    await waitForGoToError(view, "No matching cells found.");
    await waitForSelection(view, initialSelection);

    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-errors-failure");
    throw new Error(
      `Bun WebView Go To error UX test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps unsupported Go To Special entries disabled in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await openGoToSpecialDialog(view);
    await waitForExpression(
      view,
      `(() => {
        const disabled = [
          'comments',
          'precedents',
          'dependents',
          'objects',
          'currentArray',
          'conditionalFormats',
          'rowDifferences',
          'dataValidation',
          'columnDifferences',
        ].every((kind) => {
          const input = document.querySelector(\`#go-to-special-\${kind}\`);
          return input instanceof HTMLInputElement && input.disabled;
        });
        const enabled = [
          'constants',
          'formulas',
          'lastCell',
          'blanks',
          'visibleCellsOnly',
          'currentRegion',
        ].every((kind) => {
          const input = document.querySelector(\`#go-to-special-\${kind}\`);
          return input instanceof HTMLInputElement && !input.disabled;
        });
        return String(disabled && enabled);
      })()`,
      "true",
    );
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-special-disabled-failure");
    throw new Error(
      `Bun WebView Go To Special disabled entries test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("selects current region and last cell from Go To Special in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "Region");
    await setCellInputFromStore(view, 0, 1, "Value");
    await setCellInputFromStore(view, 1, 0, "North");
    await setCellInputFromStore(view, 1, 1, "10");
    await setCellInputFromStore(view, 6, 3, "Tail");
    await setActiveCellFromStore(view, 1, 1);

    await submitGoToSpecialKind(view, "currentRegion");
    await waitForSelection(view, {
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
      ],
    });

    await submitGoToSpecialKind(view, "lastCell");
    await waitForSelection(view, {
      activeCell: { row: 6, col: 3 },
      ranges: [
        { start: { row: 6, col: 3 }, end: { row: 6, col: 3 } },
      ],
    });
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-current-region-last-cell-failure");
    throw new Error(
      `Bun WebView Go To current region/last cell test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("selects blanks, constants, and formulas from Go To Special in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 0, 1, "=A1+5");
    await setCellInputFromStore(view, 0, 2, "=UNKNOWN()");
    await setCellInputFromStore(view, 1, 1, "text");

    await setSelection(view, 0, 0, 1, 2);
    await submitGoToSpecialKind(view, "blanks");
    await waitForSelection(view, {
      activeCell: { row: 1, col: 0 },
      ranges: [
        { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
        { start: { row: 1, col: 2 }, end: { row: 1, col: 2 } },
      ],
    });

    await setSelection(view, 0, 0, 1, 2);
    await submitGoToSpecialKind(view, "constants");
    await waitForSelection(view, {
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
        { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      ],
    });

    await setSelection(view, 0, 0, 1, 2);
    await submitGoToSpecialKind(view, "formulas");
    await waitForSelection(view, {
      activeCell: { row: 0, col: 1 },
      ranges: [
        { start: { row: 0, col: 1 }, end: { row: 0, col: 2 } },
      ],
    });
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-special-predicates-failure");
    throw new Error(
      `Bun WebView Go To Special predicate test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("filters Go To Special constants and formulas by value type in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 0, 1, "text");
    await setCellInputFromStore(view, 0, 2, "TRUE");
    await setCellInputFromStore(view, 0, 3, "=A1+5");
    await setCellInputFromStore(view, 0, 4, "=UNKNOWN()");

    await setSelection(view, 0, 0, 0, 4);
    await submitGoToSpecialKindWithValueTypes(view, "constants", ["text"]);
    await waitForSelection(view, {
      activeCell: { row: 0, col: 1 },
      ranges: [
        { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
      ],
    });

    await setSelection(view, 0, 0, 0, 4);
    await submitGoToSpecialKindWithValueTypes(view, "formulas", ["errors"]);
    await waitForSelection(view, {
      activeCell: { row: 0, col: 4 },
      ranges: [
        { start: { row: 0, col: 4 }, end: { row: 0, col: 4 } },
      ],
    });

    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-special-value-types-failure");
    throw new Error(
      `Bun WebView Go To Special value type test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("selects visible cells only from Go To Special in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-data', JSON.stringify({
        sheets: {
          sheet_1: {
            id: 'sheet_1',
            name: 'Sheet1',
            cells: {},
            borderEdges: {},
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: { 2: true },
            hiddenRows: { 1: true },
            filteredRows: { 3: true },
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );

    await setSelection(view, 0, 0, 4, 3);
    await submitGoToSpecialKind(view, "visibleCellsOnly");
    await waitForSelection(view, {
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } },
        { start: { row: 0, col: 3 }, end: { row: 0, col: 3 } },
        { start: { row: 2, col: 0 }, end: { row: 2, col: 1 } },
        { start: { row: 2, col: 3 }, end: { row: 2, col: 3 } },
        { start: { row: 4, col: 0 }, end: { row: 4, col: 1 } },
        { start: { row: 4, col: 3 }, end: { row: 4, col: 3 } },
      ],
    });
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-selection-range-index]').length >= 4)`,
      "true",
    );
    await clearSpreadsheetStorage(view);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-go-to-visible-cells-only-failure");
    throw new Error(
      `Bun WebView Go To visible cells only test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows a grid context menu with clipboard and structural actions", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));

      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.sheets[sheetId].cells['0,0'] = {
        input: '=1+1',
        value: null,
      };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );

    await selectCellFromNameBox(view, "A1");
    await view.click('button[aria-label="Copy"]');

    await selectCellFromNameBox(view, "B1");
    await rightClickActiveSelection(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        const pasteSpecial = document.querySelector('[data-testid="grid-context-menu-paste-special-trigger"]');
        if (!(menu instanceof HTMLElement) || !(pasteSpecial instanceof HTMLButtonElement)) {
          return 'false';
        }
        return String(
          menu.textContent?.includes('Cut')
          && menu.textContent?.includes('Copy')
          && menu.textContent?.includes('Paste')
          && menu.textContent?.includes('Paste special')
          && menu.textContent?.includes('Clear content')
          && menu.textContent?.includes('Insert rows above')
          && menu.textContent?.includes('Insert columns left')
          && !pasteSpecial.disabled
        );
      })()`,
      "true",
    );
    await hoverElement(view, '[data-testid="grid-context-menu-paste-special-trigger"]');
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        const trigger = document.querySelector('[data-testid="grid-context-menu-paste-special-trigger"]');
        const submenu = document.querySelector('[data-testid="grid-context-menu-paste-special"]');
        if (
          !(menu instanceof HTMLElement)
          || !(trigger instanceof HTMLElement)
          || !(submenu instanceof HTMLElement)
        ) {
          return 'false';
        }

        const menuRect = menu.getBoundingClientRect();
        const triggerRect = trigger.getBoundingClientRect();
        const submenuRect = submenu.getBoundingClientRect();
        return String(
          submenu.textContent?.includes('Values')
          && submenu.textContent?.includes('Formats')
          && submenuRect.left >= menuRect.right - 12
          && submenuRect.left <= menuRect.right + 4
          && Math.abs(submenuRect.top - (triggerRect.top - 4)) <= 8
        );
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-grid-context-menu-failure");
    throw new Error(
      `Bun WebView grid context menu test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows row and column scoped menus when right-clicking inside selected axes", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );

    await selectCellFromNameBox(view, "A1");
    await view.click('button[aria-label="Copy"]');

    await view.click('[data-testid="column-header-cell-1"]');
    await rightClickCell(view, 5, 1);
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        if (!(menu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          menu.getAttribute('aria-label') === 'Column actions'
          && menu.textContent?.includes('Cut')
          && menu.textContent?.includes('Copy')
          && menu.textContent?.includes('Paste')
          && menu.textContent?.includes('Paste special')
          && menu.textContent?.includes('Hide columns')
          && menu.textContent?.includes('Clear content')
          && menu.textContent?.includes('Insert columns left')
          && !menu.textContent?.includes('Insert rows above')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="row-header-cell-4"]');
    await rightClickCell(view, 4, 3);
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        if (!(menu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          menu.getAttribute('aria-label') === 'Row actions'
          && menu.textContent?.includes('Cut')
          && menu.textContent?.includes('Copy')
          && menu.textContent?.includes('Paste')
          && menu.textContent?.includes('Paste special')
          && menu.textContent?.includes('Hide rows')
          && menu.textContent?.includes('Clear content')
          && menu.textContent?.includes('Insert rows above')
          && !menu.textContent?.includes('Insert columns left')
        );
      })()`,
      "true",
    );

    await hoverElement(view, '[data-testid="grid-context-menu-paste-special-trigger"]');
    await waitForExpression(
      view,
      `(() => {
        const submenu = document.querySelector('[data-testid="grid-context-menu-paste-special"]');
        if (!(submenu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          submenu.textContent?.includes('Values')
          && submenu.textContent?.includes('Formats')
          && submenu.textContent?.includes('Formulas')
          && !submenu.textContent?.includes('Column widths')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="grid-context-menu-hide-rows"]');
    await rightClickSelector(view, '[data-testid="row-header-cell-5"]');
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        if (!(menu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          menu.getAttribute('aria-label') === 'Row actions'
          && menu.textContent?.includes('Show hidden rows')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="grid-context-menu-show-hidden-rows"]');
    await rightClickSelector(view, '[data-testid="column-header-cell-1"]');
    await view.click('[data-testid="grid-context-menu-hide-columns"]');
    await rightClickSelector(view, '[data-testid="column-header-cell-2"]');
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        if (!(menu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          menu.getAttribute('aria-label') === 'Column actions'
          && menu.textContent?.includes('Show hidden columns')
        );
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-grid-axis-context-menu-failure");
    throw new Error(
      `Bun WebView grid axis context menu test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows filter header buttons for explicit filter ranges and applies a column value", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));

      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.sheets[sheetId].cells['0,0'] = { input: 'Status', value: 'Status' };
      data.sheets[sheetId].cells['0,1'] = { input: 'Amount', value: 'Amount' };
      data.sheets[sheetId].cells['1,0'] = { input: 'Open', value: 'Open' };
      data.sheets[sheetId].cells['1,1'] = { input: '10', value: 10 };
      data.sheets[sheetId].cells['2,0'] = { input: 'Closed', value: 'Closed' };
      data.sheets[sheetId].cells['2,1'] = { input: '20', value: 20 };
      data.sheets[sheetId].cells['3,0'] = { input: 'Open', value: 'Open' };
      data.sheets[sheetId].cells['3,1'] = { input: '30', value: 30 };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 1 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-0"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        const search = document.querySelector('[data-testid="filter-header-menu-search"]');
        const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
        return String(
          dialog instanceof HTMLElement
          && search instanceof HTMLInputElement
          && operator instanceof HTMLSelectElement
          && dialog.getAttribute('role') === 'dialog'
          && dialog.textContent?.includes('Closed')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-sort-ascending"]');
    await clickCell(view, 1, 0);
    await waitForFormulaBarValue(view, "Closed");

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        const search = document.querySelector('[data-testid="filter-header-menu-search"]');
        const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
        return String(
          dialog instanceof HTMLElement
          && search instanceof HTMLInputElement
          && operator instanceof HTMLSelectElement
          && dialog.getAttribute('role') === 'dialog'
          && dialog.textContent?.includes('Closed')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-auto-apply"]');

    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-search"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing filter search input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      descriptor?.set?.call(input, 'clo');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        return String(
          dialog instanceof HTMLElement
          && dialog.textContent?.includes('Closed')
          && !dialog.textContent?.includes('Pending')
        );
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-search"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing filter search input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      descriptor?.set?.call(input, '');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        return String(
          dialog instanceof HTMLElement
          && dialog.textContent?.includes('Closed')
          && dialog.textContent?.includes('Open')
        );
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      for (const node of document.querySelectorAll('[data-testid^="filter-header-menu-option-"]')) {
        if (!(node instanceof HTMLElement)) continue;
        const text = node.textContent ?? '';
        const checkbox = node.querySelector('input[type="checkbox"]');
        if (!(checkbox instanceof HTMLInputElement)) continue;
        if (text.includes('Open') && checkbox.checked) {
          checkbox.click();
        }
      }
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const options = [...document.querySelectorAll('[data-testid^="filter-header-menu-option-"]')];
        const checked = options.filter((node) => {
          if (!(node instanceof HTMLElement)) return false;
          const checkbox = node.querySelector('input[type="checkbox"]');
          return (
            node.textContent?.includes('Closed')
            && checkbox instanceof HTMLInputElement
            && checkbox.checked
          );
        }).length;
        const totalChecked = options.filter((node) => {
          if (!(node instanceof HTMLElement)) return false;
          const checkbox = node.querySelector('input[type="checkbox"]');
          return checkbox instanceof HTMLInputElement && checkbox.checked;
        }).length;

        return String(checked === 1 && totalChecked === 1);
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-apply"]');
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-0"]');
        return String(button instanceof HTMLButtonElement && button.dataset.filtered === 'true');
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-header-button-failure");
    throw new Error(
      `Bun WebView filter header button test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("supports keyboard navigation inside the filter header menu in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));

      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.sheets[sheetId].cells['0,0'] = { input: 'Status', value: 'Status' };
      data.sheets[sheetId].cells['1,0'] = { input: 'Open', value: 'Open' };
      data.sheets[sheetId].cells['2,0'] = { input: 'Closed', value: 'Closed' };
      data.sheets[sheetId].cells['3,0'] = { input: 'Pending', value: 'Pending' };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 0 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-0"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "filter-header-menu-search",
    );

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "filter-header-menu-select-all-checkbox",
    );

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const active = document.activeElement;
        const row = active instanceof HTMLElement
          ? active.closest('[data-testid^="filter-header-menu-option-"]')
          : null;
        return row?.textContent?.includes('Closed') ? 'Closed' : '';
      })()`,
      "Closed",
    );

    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const active = document.activeElement;
        return String(active instanceof HTMLInputElement && active.checked === false);
      })()`,
      "true",
    );

    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        const active = document.activeElement;
        return String(!dialog && active?.getAttribute('data-testid') === 'filter-header-button-0');
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-keyboard-navigation-failure");
    throw new Error(
      `Bun WebView filter keyboard navigation test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("creates and clears a filter from the toolbar toggle using the current region in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));

      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.sheets[sheetId].cells['0,0'] = { input: 'Status', value: 'Status' };
      data.sheets[sheetId].cells['0,1'] = { input: 'Amount', value: 'Amount' };
      data.sheets[sheetId].cells['1,0'] = { input: 'Open', value: 'Open' };
      data.sheets[sheetId].cells['1,1'] = { input: '10', value: 10 };
      data.sheets[sheetId].cells['2,0'] = { input: 'Closed', value: 'Closed' };
      data.sheets[sheetId].cells['2,1'] = { input: '20', value: 20 };
      data.sheets[sheetId].cells['3,0'] = { input: 'Pending', value: 'Pending' };
      data.sheets[sheetId].cells['3,1'] = { input: '30', value: 30 };
      delete data.sheets[sheetId].filters;
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="toolbar-filter-toggle"]'))`,
      "true",
    );

    await setSelection(view, 2, 1, 2, 1);
    await waitForActiveCellLabel(view, "B3");
    await waitForExpression(view, `document.querySelector('[data-testid="toolbar-filter-toggle"]')?.getAttribute('aria-label') ?? ''`, "Create filter");
    await view.click('[data-testid="toolbar-filter-toggle"]');

    await waitForExpression(
      view,
      `String(
        !!document.querySelector('[data-testid="filter-header-button-0"]')
        && !!document.querySelector('[data-testid="filter-header-button-1"]')
      )`,
      "true",
    );
    await waitForExpression(view, `document.querySelector('[data-testid="toolbar-filter-toggle"]')?.getAttribute('aria-label') ?? ''`, "Clear filter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const range = data.sheets?.[sheetId]?.filters?.range;
        return range ? JSON.stringify(range) : '';
      })()`,
      '{"start":{"row":0,"col":0},"end":{"row":3,"col":1}}',
    );

    await view.click('[data-testid="toolbar-filter-toggle"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="toolbar-filter-toggle"]')?.getAttribute('aria-label') ?? ''`,
      "Create filter",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-toolbar-filter-toggle-failure");
    throw new Error(
      `Bun WebView toolbar filter toggle test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows color filter options and sorts or filters by fill color in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));

      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.sheets[sheetId].cells['0,0'] = { input: 'Status', value: 'Status' };
      data.sheets[sheetId].cells['1,0'] = { input: 'Pending', value: 'Pending' };
      data.sheets[sheetId].cells['2,0'] = { input: 'Open', value: 'Open', format: { bgColor: '#34A853' } };
      data.sheets[sheetId].cells['3,0'] = { input: 'Closed', value: 'Closed' };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 0 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-0"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        const sortColor = document.querySelector('[data-testid="filter-header-menu-sort-color"]');
        const filterColor = document.querySelector('[data-testid="filter-header-menu-filter-color"]');
        return String(
          dialog instanceof HTMLElement
          && sortColor instanceof HTMLButtonElement
          && filterColor instanceof HTMLButtonElement
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-filter-color"]');
    await waitForExpression(
      view,
      `(() => {
        const trigger = document.querySelector('[data-testid="filter-header-menu-filter-color"]');
        const menu = document.querySelector('[data-testid="filter-header-menu-filter-color-menu"]');
        const bgTarget = document.querySelector('[data-testid="filter-header-menu-filter-color-target-bgColor"]');
        const textTarget = document.querySelector('[data-testid="filter-header-menu-filter-color-target-textColor"]');
        if (!(trigger instanceof HTMLButtonElement) || !(menu instanceof HTMLElement)) {
          return "false";
        }
        const triggerRect = trigger.getBoundingClientRect();
        const menuRect = menu.getBoundingClientRect();
        return String(
          bgTarget instanceof HTMLButtonElement
          && textTarget instanceof HTMLButtonElement
          && textTarget.disabled
          && Math.abs(menuRect.left - triggerRect.left) <= 12
          && menuRect.top >= triggerRect.bottom - 2
        );
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-search"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing filter search input');
      }
      input.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }));
      input.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
      input.focus();
      input.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
      input.dispatchEvent(new MouseEvent('click', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `String(!document.querySelector('[data-testid="filter-header-menu-filter-color-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-filter-color"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-menu-filter-color-target-bgColor"]'))`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-filter-color-target-bgColor"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-menu-filter-color-option-bgColor-34a853"]'))`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-filter-color-option-bgColor-34a853"]');

    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-0"]');
        const trigger = document.querySelector('[data-testid="filter-header-menu-filter-color"]');
        return String(
          button instanceof HTMLButtonElement
          && button.dataset.filtered === 'true'
          && trigger instanceof HTMLButtonElement
          && trigger.textContent?.includes('Cell Color')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-clear-filter"]');

    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-0"]');
        return String(button instanceof HTMLButtonElement && button.dataset.filtered !== 'true');
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-sort-color"]');
    await waitForExpression(
      view,
      `(() => {
        const bgTarget = document.querySelector('[data-testid="filter-header-menu-sort-color-target-bgColor"]');
        const textTarget = document.querySelector('[data-testid="filter-header-menu-sort-color-target-textColor"]');
        return String(
          bgTarget instanceof HTMLButtonElement
          && textTarget instanceof HTMLButtonElement
          && textTarget.disabled
        );
      })()`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-sort-color-target-bgColor"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-menu-sort-color-option-bgColor-34a853"]'))`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-sort-color-option-bgColor-34a853"]');

    await clickCell(view, 1, 0);
    await waitForFormulaBarValue(view, "Open");

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const trigger = document.querySelector('[data-testid="filter-header-menu-sort-color"]');
        return String(trigger instanceof HTMLButtonElement && trigger.textContent?.includes('Cell Color'));
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-color-failure");
    throw new Error(
      `Bun WebView filter color test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("adapts filter condition operators to a numeric column in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));

      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.locale = 'fr-FR';
      data.decimalSeparator = ',';
      data.thousandsSeparator = '.';
      data.sheets[sheetId].cells['0,0'] = { input: 'Product', value: 'Product' };
      data.sheets[sheetId].cells['0,1'] = { input: 'Amount', value: 'Amount' };
      data.sheets[sheetId].cells['1,0'] = { input: 'P1', value: 'P1' };
      data.sheets[sheetId].cells['1,1'] = { input: '1,5', value: 1.5 };
      data.sheets[sheetId].cells['2,0'] = { input: 'P2', value: 3 };
      data.sheets[sheetId].cells['2,1'] = { input: '3', value: 3 };
      data.sheets[sheetId].cells['3,0'] = { input: 'P3', value: 'P3' };
      data.sheets[sheetId].cells['3,1'] = { input: '12,5', value: 12.5 };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 1 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-1"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-1"]');
    await waitForExpression(
      view,
      `(() => {
        const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
        if (!(operator instanceof HTMLSelectElement)) {
          return 'false';
        }
        const values = [...operator.options].map((option) => option.value);
        return String(
          values.includes('greaterThan')
          && values.includes('blank')
          && !values.includes('beginsWith')
        );
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
      if (!(operator instanceof HTMLSelectElement)) {
        throw new Error('Missing numeric operator select');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value');
      descriptor?.set?.call(operator, 'greaterThan');
      operator.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-condition-0-value"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing numeric condition input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      descriptor?.set?.call(input, '2,5');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-1"]');
        return String(button instanceof HTMLButtonElement && button.dataset.filtered === 'true');
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-numeric-column-failure");
    throw new Error(
      `Bun WebView numeric filter menu test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("adapts filter condition operators to a date column in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));

      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      const dateSerial = (year, month, day) =>
        (Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / 86400000;

      data.locale = 'en-US';
      data.dateOrderPreference = 'mdy';
      data.sheets[sheetId].cells['0,0'] = { input: 'Due', value: 'Due' };
      data.sheets[sheetId].cells['1,0'] = {
        input: '1/1/2024',
        value: dateSerial(2024, 1, 1),
        source: { kind: 'temporal', temporalKind: 'date' },
      };
      data.sheets[sheetId].cells['2,0'] = {
        input: '1/2/2024',
        value: dateSerial(2024, 1, 2),
        source: { kind: 'temporal', temporalKind: 'date' },
      };
      data.sheets[sheetId].cells['3,0'] = {
        input: '1/3/2024',
        value: dateSerial(2024, 1, 3),
        source: { kind: 'temporal', temporalKind: 'date' },
      };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 0 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-0"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
        if (!(operator instanceof HTMLSelectElement)) {
          return 'false';
        }
        const values = [...operator.options].map((option) => option.value);
        const labels = [...operator.options].map((option) => option.textContent?.trim() ?? '');
        return String(
          values.includes('dateAfter')
          && values.includes('dateBefore')
          && values.includes('dateEquals')
          && labels.includes('After')
          && labels.includes('On Date')
          && !values.includes('greaterThan')
          && !values.includes('beginsWith')
        );
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
      if (!(operator instanceof HTMLSelectElement)) {
        throw new Error('Missing date operator select');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value');
      descriptor?.set?.call(operator, 'dateAfter');
      operator.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-condition-0-value"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing date condition input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      descriptor?.set?.call(input, '1/2/2024');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-0"]');
        return String(button instanceof HTMLButtonElement && button.dataset.filtered === 'true');
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-date-column-failure");
    throw new Error(
      `Bun WebView date filter menu test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("resolves collapsed hidden-column borders from the visible owner in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
      localStorage.setItem('msheet-data', JSON.stringify({
        sheets: {
          sheet_1: {
            id: 'sheet_1',
            name: 'Sheet1',
            cells: {},
            borderEdges: {
              'v:3:1': {
                start: {
                  style: { color: '#111827', width: 1, lineStyle: 'solid' },
                  order: 1,
                },
              },
            },
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: { 2: true },
            hiddenRows: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-border-edge-key="v:3:1"]'))`,
      "false",
    );

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
      localStorage.setItem('msheet-data', JSON.stringify({
        sheets: {
          sheet_1: {
            id: 'sheet_1',
            name: 'Sheet1',
            cells: {},
            borderEdges: {
              'v:3:1': {
                end: {
                  style: { color: '#111827', width: 1, lineStyle: 'solid' },
                  order: 1,
                },
              },
            },
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: { 2: true },
            hiddenRows: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const edge = document.querySelector('[data-border-edge-key="v:3:1"]');
        if (!(edge instanceof HTMLElement)) {
          return 'missing';
        }

        return edge.style.backgroundColor || 'none';
      })()`,
      "rgb(17, 24, 39)",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-hidden-column-border-ownership-failure");
    throw new Error(
      `Bun WebView hidden-column border ownership test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("commits formula-bar edits using exponentiation and postfix percent in a real browser", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForActiveCellLabel(view, "A1");

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type("12");
    await waitForFormulaBarValue(view, "12");
    await pressKey(view, "Enter");
    await waitForActiveCellLabel(view, "A1");
    await waitForFormulaBarValue(view, "12");

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cell = data.sheets?.[sheetId]?.cells?.['0,0'];
        if (!cell) return '';
        return JSON.stringify({
          input: cell.input,
          value: cell.value?.value ?? cell.value ?? null,
        });
      })()`,
      '{"input":"12","value":12}',
    );

    await clickCell(view, 0, 1);
    await waitForActiveCellLabel(view, "B1");
    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type("=A1^2");
    await waitForFormulaBarValue(view, "=A1^2");
    await pressKey(view, "Enter");
    await waitForActiveCellLabel(view, "B1");
    await waitForFormulaBarValue(view, "=A1^2");

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cell = data.sheets?.[sheetId]?.cells?.['0,1'];
        if (!cell) return '';
        return JSON.stringify({
          input: cell.input,
          value: cell.value?.value ?? cell.value ?? null,
        });
      })()`,
      '{"input":"=A1^2","value":144}',
    );

    await clickCell(view, 0, 2);
    await waitForActiveCellLabel(view, "C1");
    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type("=(A1+5)%");
    await waitForFormulaBarValue(view, "=(A1+5)%");
    await pressKey(view, "Enter");
    await waitForActiveCellLabel(view, "C1");
    await waitForFormulaBarValue(view, "=(A1+5)%");

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cell = data.sheets?.[sheetId]?.cells?.['0,2'];
        if (!cell) return '';
        const value = cell.value?.value ?? cell.value ?? null;
        return JSON.stringify({
          input: cell.input,
          value: typeof value === "number" ? Number(value.toFixed(6)) : value,
        });
      })()`,
      '{"input":"=(A1+5)%","value":0.17}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-formula-operators-failure");
    throw new Error(
      `Bun WebView formula operator smoke test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows in-cell autocomplete near the edited cell instead of the formula bar", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);
    for (let index = 0; index < 10; index += 1) {
      await pressKey(view, "ArrowDown");
    }
    for (let index = 0; index < 5; index += 1) {
      await pressKey(view, "ArrowRight");
    }
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "F11",
    );

    await pressKey(view, "=");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );

    await view.type("su");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="formula-autocomplete-menu"]');
        return menu instanceof HTMLElement && menu.textContent?.includes('SUM') ? 'true' : 'false';
      })()`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="formula-autocomplete-menu"]');
        const editor = document.querySelector('textarea[aria-label="Cell editor"]');
        const formulaBar = document.querySelector('textarea[aria-label="Formula bar"]');
        if (
          !(menu instanceof HTMLElement)
          || !(editor instanceof HTMLTextAreaElement)
          || !(formulaBar instanceof HTMLTextAreaElement)
        ) {
          return '';
        }

        const menuRect = menu.getBoundingClientRect();
        const editorRect = editor.getBoundingClientRect();
        const formulaBarRect = formulaBar.getBoundingClientRect();
        return JSON.stringify({
          nearEditor:
            Math.abs(menuRect.left - editorRect.left) <= 24
            && menuRect.top >= (editorRect.bottom - 2)
            && menuRect.top <= (editorRect.bottom + 16),
          awayFromFormulaBar: menuRect.top > (formulaBarRect.bottom + 120),
        });
      })()`,
      '{"nearEditor":true,"awayFromFormulaBar":true}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autocomplete-anchor-failure");
    throw new Error(
      `Bun WebView autocomplete positioning test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("supports arrow navigation and escape dismissal in the autocomplete menu", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-root"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);

    await pressKey(view, "=");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );

    await view.type("su");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const option = document.querySelector('[data-testid="formula-autocomplete-option-0"]');
        return option?.getAttribute('aria-selected') ?? '';
      })()`,
      "true",
    );

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const option = document.querySelector('[data-testid="formula-autocomplete-option-1"]');
        return option?.getAttribute('aria-selected') ?? '';
      })()`,
      "true",
    );

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const option = document.querySelector('[data-testid="formula-autocomplete-option-2"]');
        return option?.getAttribute('aria-selected') ?? '';
      })()`,
      "true",
    );

    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "false",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autocomplete-keyboard-failure");
    throw new Error(
      `Bun WebView autocomplete keyboard test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows semicolon autocomplete parameter previews in decimal-comma mode", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };

      data.decimalSeparator = ',';
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('textarea[aria-label="Formula bar"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('textarea[aria-label="Formula bar"]');
      if (!(input instanceof HTMLTextAreaElement)) {
        throw new Error('Missing formula bar');
      }

      input.focus();
    })()`);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );

    await view.type("=su");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const options = Array.from(document.querySelectorAll('[role="option"]'));
        const sum = options.find((option) => option.textContent?.includes('SUM'));
        if (!(sum instanceof HTMLElement)) return 'false';
        const text = sum.textContent ?? '';
        return String(
          text.includes('SUM')
          && text.includes('Function')
          && text.includes('number1; [number2]; ...'),
        );
      })()`,
      "true",
    );

    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SUM(",
    );
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "SUM(number1; [number2]; ...)",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-localized-autocomplete-preview-failure");
    throw new Error(
      `Bun WebView decimal-comma autocomplete preview test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("snaps the narrowed autocomplete results to the matching entry", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-root"]'))`,
      "true",
    );

    await view.click('input[aria-label="Name box"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Name box",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Name box"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing name box input');
      }

      input.focus();
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await view.type("Sales");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "Sales",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);
    for (let index = 0; index < 28; index += 1) {
      await pressKey(view, "ArrowDown");
    }
    await pressKey(view, "ArrowRight");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B29",
    );

    await pressKey(view, "=");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );

    await view.type("sum(s");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "true",
    );

    await view.type("a");
    await waitForExpression(
      view,
      `(() => {
        const options = Array.from(document.querySelectorAll('[data-testid^="formula-autocomplete-option-"]'));
        const selected = options.find((option) => option.getAttribute('aria-selected') === 'true');
        const label = selected?.querySelector('.font-medium')?.textContent ?? '';
        return JSON.stringify({
          count: options.length,
          label,
        });
      })()`,
      '{"count":1,"label":"Sales"}',
    );
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="formula-autocomplete-menu"]');
        const editor = document.querySelector('textarea[aria-label="Cell editor"]');
        if (!(menu instanceof HTMLElement) || !(editor instanceof HTMLTextAreaElement)) {
          return '';
        }

        const menuRect = menu.getBoundingClientRect();
        const editorRect = editor.getBoundingClientRect();
        return JSON.stringify({
          aboveEditor: menuRect.bottom <= (editorRect.top + 8),
          snappedToEditor: Math.abs(menuRect.bottom - editorRect.top) <= 8,
        });
      })()`,
      '{"aboveEditor":true,"snappedToEditor":true}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autocomplete-narrowing-failure");
    throw new Error(
      `Bun WebView autocomplete narrowing test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows localized function signature help and highlights the active argument", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForActiveCellLabel(view, "A1");

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );

    await view.type("=sum(");
    await waitForFormulaBarValue(view, "=sum(");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-signature-help"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        const active = help?.querySelector('[aria-current="true"]');
        return JSON.stringify({
          text: help?.textContent ?? '',
          active: active?.textContent ?? '',
        });
      })()`,
      '{"text":"SUM(number1, [number2], ...)","active":"number1"}',
    );

    await view.type("1,");
    await waitForFormulaBarValue(view, "=sum(1,");
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        const active = help?.querySelector('[aria-current="true"]');
        return JSON.stringify({
          text: help?.textContent ?? '',
          active: active?.textContent ?? '',
        });
      })()`,
      '{"text":"SUM(number1, [number2], ...)","active":"number2"}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-signature-help-failure");
    throw new Error(
      `Bun WebView signature help test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("redisplays saved formulas and signature help with semicolon separators in decimal-comma mode", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.decimalSeparator = ',';
      data.sheets[sheetId].cells['0,0'] = {
        input: '=SUM(B1,C1)',
        value: null,
      };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForActiveCellLabel(view, "A1");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SUM(B1;C1)",
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await waitForFormulaBarValue(view, "=SUM(B1;C1)");
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "SUM(number1; [number2]; ...)",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-localized-formula-surface-failure");
    throw new Error(
      `Bun WebView localized formula surface test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("uses semicolons as formula ref-insert triggers in decimal-comma mode", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.locale = 'fr-FR';
      data.decimalSeparator = ',';
      data.sheets[sheetId].cells['1,0'] = { input: '15', value: null };
      data.sheets[sheetId].cells['0,1'] = { input: '20', value: null };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1",
    );
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("=SOMME(");

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SOMME(A2",
    );

    await view.type(";");
    await pressKey(view, "ArrowRight");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SOMME(A2;B1",
    );

    await view.type(")");
    await pressKey(view, "Enter");

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cell = data.sheets?.[sheetId]?.cells?.['0,0'];
        if (!cell) return '';
        return JSON.stringify({
          input: cell.input,
          value: cell.value?.value ?? cell.value ?? null,
        });
      })()`,
      '{"input":"=SUM(A2,B1)","value":35}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-localized-ref-insert-failure");
    throw new Error(
      `Bun WebView localized ref insertion test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("pastes formula results as localized frozen values in decimal-comma mode", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));

      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.locale = 'fr-FR';
      data.decimalSeparator = ',';
      data.sheets[sheetId].cells['0,0'] = { input: '120000', value: null };
      data.sheets[sheetId].cells['1,0'] = {
        input: '=A1/1.3',
        value: null,
        format: { displayFormat: '#,##0.00' },
      };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForActiveCellLabel(view, "A1");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }
      grid.focus();
    })()`);
    await pressKey(view, "ArrowDown");
    await waitForActiveCellLabel(view, "A2");
    await view.click('button[aria-label="Copy"]');

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }
      grid.focus();
    })()`);
    await pressKey(view, "ArrowDown");
    await pressKey(view, "ArrowDown");
    await waitForActiveCellLabel(view, "A4");
    await view.click('button[title="Paste special"]');
    await view.click('button[aria-label="Values"]');

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cell = sheetId ? data.sheets?.[sheetId]?.cells?.['3,0'] : null;
        return JSON.stringify({
          input: cell?.input ?? null,
          value: cell?.value?.value ?? null,
        });
      })()`,
      '{"input":"92307,69","value":92307.69}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-localized-paste-values-failure");
    throw new Error(
      `Bun WebView localized paste-values test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("updates locale from settings and localizes formula display", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForActiveCellLabel(view, "A1");

    await view.evaluate(`(() => {
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.sheets[sheetId].cells['0,0'] = {
        input: '2/1/2024',
        value: null,
      };
      data.sheets[sheetId].cells['0,1'] = {
        input: '1.234,5',
        value: null,
      };
      data.sheets[sheetId].cells['0,2'] = {
        input: '=SUM(1,2)',
        value: null,
      };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await clickSettingsButton(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const dialog = document.querySelector('[role="dialog"][aria-label="Global settings"]');
      if (!(dialog instanceof HTMLElement)) {
        throw new Error('Missing settings dialog');
      }

      const findControl = (labelText, selector) => {
        const label = Array.from(dialog.querySelectorAll('label'))
          .find((entry) => entry.textContent?.includes(labelText));
        const control = label?.querySelector(selector);
        if (!(control instanceof HTMLElement)) {
          throw new Error('Missing control for ' + labelText);
        }
        return control;
      };

      const locale = findControl('Locale', 'select');
      if (!(locale instanceof HTMLSelectElement)) {
        throw new Error('Locale control is not a select');
      }
      locale.value = 'fr-FR';
      locale.dispatchEvent(new Event('change', { bubbles: true }));

      const decimal = findControl('Decimal separator', 'input');
      if (!(decimal instanceof HTMLInputElement)) {
        throw new Error('Decimal separator control is not an input');
      }
      decimal.value = ',';
      decimal.dispatchEvent(new Event('input', { bubbles: true }));

      const thousands = findControl('Thousands separator', 'input');
      if (!(thousands instanceof HTMLInputElement)) {
        throw new Error('Thousands separator control is not an input');
      }
      thousands.value = '.';
      thousands.dispatchEvent(new Event('input', { bubbles: true }));

      const submit = Array.from(dialog.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Apply');
      if (!(submit instanceof HTMLButtonElement)) {
        throw new Error('Missing settings submit button');
      }
      submit.click();
    })()`);

    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "false",
    );

    await clickCell(view, 0, 2);
    await waitForActiveCellLabel(view, "C1");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SOMME(1;2)",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const formulaCell = data.sheets?.[sheetId]?.cells?.['0,2'];
        return JSON.stringify({
          locale: data.locale ?? '',
          functionLanguage: data.functionLanguage ?? '',
          input: formulaCell?.input ?? '',
        });
      })()`,
      '{"locale":"fr-FR","functionLanguage":"","input":"=SUM(1,2)"}',
      6_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-locale-settings-failure");
    throw new Error(
      `Bun WebView locale settings test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("allows splitting function language from spreadsheet locale in settings", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.sheets[sheetId].cells['0,0'] = { input: '2/1/2024', value: null };
      data.sheets[sheetId].cells['0,1'] = { input: 'TRUE', value: null };
      data.sheets[sheetId].cells['0,2'] = { input: '=SUM(1,2)', value: null };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await clickSettingsButton(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const dialog = document.querySelector('[role="dialog"][aria-label="Global settings"]');
      if (!(dialog instanceof HTMLElement)) {
        throw new Error('Missing settings dialog');
      }

      const findControl = (labelText, selector) => {
        const label = Array.from(dialog.querySelectorAll('label'))
          .find((entry) => entry.textContent?.includes(labelText));
        const control = label?.querySelector(selector);
        if (!(control instanceof HTMLElement)) {
          throw new Error('Missing control for ' + labelText);
        }
        return control;
      };

      const locale = findControl('Locale', 'select');
      if (!(locale instanceof HTMLSelectElement)) {
        throw new Error('Locale control is not a select');
      }
      locale.value = 'fr-FR';
      locale.dispatchEvent(new Event('change', { bubbles: true }));

      const functionLanguage = findControl('Function language', 'select');
      if (!(functionLanguage instanceof HTMLSelectElement)) {
        throw new Error('Function language control is not a select');
      }
      functionLanguage.value = 'en';
      functionLanguage.dispatchEvent(new Event('change', { bubbles: true }));

      const decimal = findControl('Decimal separator', 'input');
      if (!(decimal instanceof HTMLInputElement)) {
        throw new Error('Decimal separator control is not an input');
      }
      decimal.value = ',';
      decimal.dispatchEvent(new Event('input', { bubbles: true }));

      const thousands = findControl('Thousands separator', 'input');
      if (!(thousands instanceof HTMLInputElement)) {
        throw new Error('Thousands separator control is not an input');
      }
      thousands.value = '.';
      thousands.dispatchEvent(new Event('input', { bubbles: true }));

      const submit = Array.from(dialog.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Apply');
      if (!(submit instanceof HTMLButtonElement)) {
        throw new Error('Missing settings submit button');
      }
      submit.click();
    })()`);

    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "false",
    );

    await clickCell(view, 0, 1);
    await waitForActiveCellLabel(view, "B1");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "TRUE",
    );

    await clickCell(view, 0, 2);
    await waitForActiveCellLabel(view, "C1");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SUM(1;2)",
    );

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        return JSON.stringify({
          locale: data.locale ?? '',
          functionLanguage: data.functionLanguage ?? '',
        });
      })()`,
      '{"locale":"fr-FR","functionLanguage":"en"}',
      6_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-function-language-split-failure");
    throw new Error(
      `Bun WebView function language split test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("updates display language from settings and localizes toolbar chrome", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await clickSettingsButton(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const dialog = document.querySelector('[role="dialog"]');
      if (!(dialog instanceof HTMLElement)) {
        throw new Error('Missing settings dialog');
      }

      const label = Array.from(dialog.querySelectorAll('label'))
        .find((entry) => entry.textContent?.includes('Display language'));
      const select = label?.querySelector('select');
      if (!(select instanceof HTMLSelectElement)) {
        throw new Error('Missing display language select');
      }

      select.value = 'fr';
      select.dispatchEvent(new Event('change', { bubbles: true }));

      const submit = Array.from(dialog.querySelectorAll('button'))
        .find((entry) => ['Apply', 'Appliquer'].includes(entry.textContent?.trim() ?? ''));
      if (!(submit instanceof HTMLButtonElement)) {
        throw new Error('Missing settings submit button');
      }
      submit.click();
    })()`);

    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Paramètres"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        return String(!!document.querySelector('button[aria-label="Copier"]'));
      })()`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-ui-settings');
        if (!raw) return '';
        const data = JSON.parse(raw);
        return JSON.stringify({ displayLanguage: data.displayLanguage ?? '' });
      })()`,
      '{"displayLanguage":"fr"}',
      6_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-display-language-settings-failure");
    throw new Error(
      `Bun WebView display language settings test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows signature help when double-click editing an existing formula and keeps autocomplete hidden on caret moves", async () => {
  await mkdir(resolve(ROOT_DIR, ".tmp"), { recursive: true });

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.click('input[aria-label="Name box"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Name box",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Name box"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing name box input');
      }

      input.focus();
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await view.type("HT");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const namedRange = data.namedRanges?.HT;
        return namedRange ? JSON.stringify(namedRange) : '';
      })()`,
      '{"name":"HT","sheetId":"sheet_1","start":{"row":0,"col":0},"end":{"row":0,"col":0}}',
    );

    await clickCell(view, 0, 1);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B1",
    );
    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type('=IF(HT>100, "gt 100", "lt 100")');
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        return data.sheets?.[sheetId]?.cells?.['0,1']?.input ?? '';
      })()`,
      '=IF(HT>100, "gt 100", "lt 100")',
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "IF(logical_test, value_if_true, [value_if_false])",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "false",
    );
    await pressKey(view, "Escape");

    await doubleClickCell(view, 0, 1);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "IF(logical_test, value_if_true, [value_if_false])",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "false",
    );

    await view.evaluate(`(() => {
      const editor = document.querySelector('textarea[aria-label="Cell editor"]');
      if (!(editor instanceof HTMLTextAreaElement)) {
        throw new Error('Missing cell editor');
      }

      const target = editor.value.indexOf('HT') + 1;
      editor.focus();
      editor.setSelectionRange(target, target);
      editor.dispatchEvent(new KeyboardEvent('keyup', {
        key: 'ArrowLeft',
        code: 'ArrowLeft',
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "IF(logical_test, value_if_true, [value_if_false])",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "false",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-existing-formula-editing-failure");
    throw new Error(
      `Bun WebView existing formula editing test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps arrow-based formula ref insertion moving after hitting a named cell", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);
    await pressKey(view, "ArrowDown");
    await pressKey(view, "ArrowRight");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B2",
    );

    await view.click('input[aria-label="Name box"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Name box",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Name box"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing name box input');
      }

      input.focus();
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await view.type("Revenue");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "Revenue",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);
    await pressKey(view, "ArrowDown");
    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B4",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);

    await pressKey(view, "=");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );

    await pressKey(view, "ArrowUp");
    await waitForExpression(
      view,
      `document.querySelector('textarea[aria-label="Cell editor"]')?.value ?? ''`,
      "=B3",
    );

    await pressKey(view, "ArrowUp");
    await waitForExpression(
      view,
      `document.querySelector('textarea[aria-label="Cell editor"]')?.value ?? ''`,
      "=Revenue",
    );

    await pressKey(view, "ArrowUp");
    await waitForExpression(
      view,
      `document.querySelector('textarea[aria-label="Cell editor"]')?.value ?? ''`,
      "=B1",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-named-ref-arrow-failure");
    throw new Error(
      `Bun WebView named-ref arrow test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
