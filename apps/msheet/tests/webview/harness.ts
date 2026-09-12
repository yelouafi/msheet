import { afterAll, beforeAll, expect } from "bun:test";
import { mkdir } from "node:fs/promises";
import { createServer } from "node:net";
import { resolve } from "node:path";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";

export { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT };
export const COL_HEADER_HEIGHT = 24;
export const ROW_HEADER_WIDTH = 50;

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

export async function waitForFormulaBarValue(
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

export async function waitForActiveCellLabel(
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

export async function waitForGridLayoutReady(
  view: Bun.WebView,
  timeoutMs: number = 5_000,
): Promise<void> {
  await waitForExpression(
    view,
    `(() => {
      const root = document.querySelector('[data-testid="grid-root"]');
      const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(root instanceof HTMLElement) || !(canvas instanceof HTMLCanvasElement)) {
        return "false";
      }

      const rootRect = root.getBoundingClientRect();
      const canvasRect = canvas.getBoundingClientRect();
      return String(
        root.clientHeight > 0
        && root.clientHeight <= window.innerHeight + 1
        && Math.abs(canvasRect.top - rootRect.top) <= 1
        && Math.abs(canvasRect.left - rootRect.left) <= 1
      );
    })()`,
    "true",
    timeoutMs,
  );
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

export async function waitForClipboardMode(
  view: Bun.WebView,
  expected: "copy" | "cut",
  timeoutMs: number = 5_000,
): Promise<void> {
  await waitForExpression(
    view,
    `(async () => {
      const { getClipboardState } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      return getClipboardState().clipboardMode ?? "";
    })()`,
    expected,
    timeoutMs,
  );
}

export interface GridViewportScrollTarget {
  scrollLeft?: number;
  scrollTop?: number;
}

export async function scrollGridViewport(
  view: Bun.WebView,
  {
    scrollLeft = 0,
    scrollTop = 0,
  }: GridViewportScrollTarget,
): Promise<void> {
  await waitForGridLayoutReady(view);
  await view.evaluate(`(async () => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error("Missing grid root");
      }

      const waitForPaint = () => new Promise((resolve) => {
        requestAnimationFrame(() => requestAnimationFrame(resolve));
      });
      const dispatchWheel = (deltaX, deltaY) => {
        grid.dispatchEvent(new WheelEvent("wheel", {
          bubbles: true,
          cancelable: true,
          deltaMode: 0,
          deltaX,
          deltaY,
        }));
      };

      dispatchWheel(-1_000_000, -1_000_000);
      await waitForPaint();
      dispatchWheel(${scrollLeft}, ${scrollTop});
      await waitForPaint();
    })()`);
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
      if (typeof indexedDB === 'undefined') return;
      await new Promise((resolve, reject) => {
        const request = indexedDB.deleteDatabase('msheet-persistence');
        request.onerror = () => reject(
          request.error ?? new Error('Unable to clear spreadsheet IndexedDB storage.'),
        );
        request.onsuccess = () => resolve();
      });
    })()`);
}

export async function selectCellFromNameBox(view: Bun.WebView, label: string): Promise<void> {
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

export async function typeIntoCellEditor(view: Bun.WebView, text: string): Promise<void> {
  await waitForExpression(
    view,
    `document.activeElement?.getAttribute('aria-label') ?? ''`,
    "Cell editor",
  );
  await view.evaluate(`(() => {
      const editor = document.querySelector('textarea[aria-label="Cell editor"]');
      if (!(editor instanceof HTMLTextAreaElement)) {
        throw new Error("Missing cell editor");
      }

      editor.focus();
      const start = editor.selectionStart ?? editor.value.length;
      const end = editor.selectionEnd ?? editor.value.length;
      const inserted = ${JSON.stringify(text)};
      const nextValue = editor.value.slice(0, start) + inserted + editor.value.slice(end);
      const descriptor = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value");
      descriptor?.set?.call(editor, nextValue);
      const nextSelection = start + inserted.length;
      editor.setSelectionRange(nextSelection, nextSelection);
      editor.dispatchEvent(new InputEvent("input", {
        bubbles: true,
        cancelable: true,
        inputType: "insertText",
        data: inserted,
      }));
    })()`);
}

export async function clickCell(
  view: Bun.WebView,
  row: number,
  col: number,
  {
    scrollLeft = 0,
    scrollTop = 0,
  }: GridViewportScrollTarget = {},
): Promise<void> {
  await waitForGridLayoutReady(view);
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(grid instanceof HTMLCanvasElement)) {
        throw new Error("Missing grid canvas");
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${ROW_HEADER_WIDTH} + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)} - ${scrollLeft});
      const clientY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)} - ${scrollTop});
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

export async function clickCellThroughHitTarget(
  view: Bun.WebView,
  row: number,
  col: number,
  {
    scrollLeft = 0,
    scrollTop = 0,
  }: GridViewportScrollTarget = {},
): Promise<void> {
  await waitForGridLayoutReady(view);
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(grid instanceof HTMLCanvasElement)) {
        throw new Error("Missing grid canvas");
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${ROW_HEADER_WIDTH} + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)} - ${scrollLeft});
      const clientY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)} - ${scrollTop});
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

export async function setSelection(view: Bun.WebView, startRow: number, startCol: number, endRow: number, endCol: number): Promise<void> {
  await view.evaluate(`(async () => {
      const { getActiveSheet, getCellData, setCellInput } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setActiveCell, setSelection } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setTableColumnTotal } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      setSelection(
        { row: ${startRow}, col: ${startCol} },
        { row: ${endRow}, col: ${endCol} },
      );
    })()`);
}

export async function setActiveCellFromStore(view: Bun.WebView, row: number, col: number): Promise<void> {
  await view.evaluate(`(async () => {
      const { getActiveSheet, getCellData, setCellInput } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setActiveCell, setSelection } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setTableColumnTotal } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      setActiveCell({ row: ${row}, col: ${col} });
    })()`);
}

export async function setCellInputFromStore(
  view: Bun.WebView,
  row: number,
  col: number,
  input: string,
): Promise<void> {
  await view.evaluate(`(async () => {
      const { getActiveSheet, getCellData, setCellInput } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setActiveCell, setSelection } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setTableColumnTotal } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      setCellInput(${row}, ${col}, ${JSON.stringify(input)});
    })()`);
}

export interface ExpectedSelectionRange {
  start: { row: number; col: number };
  end: { row: number; col: number };
}

export interface ExpectedSelection {
  activeCell: { row: number; col: number };
  ranges: ExpectedSelectionRange[];
}

export async function waitForSelection(view: Bun.WebView, expected: ExpectedSelection): Promise<void> {
  await waitForExpression(
    view,
    `(async () => {
      const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { selection } = getSpreadsheetStoreDebugSnapshot();
      return JSON.stringify({
        activeCell: selection.activeCell,
        ranges: selection.ranges,
      });
    })()`,
    JSON.stringify(expected),
  );
}

export async function openGoToDialog(view: Bun.WebView): Promise<void> {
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

export async function submitGoToTarget(view: Bun.WebView, target: string): Promise<void> {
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

export async function openGoToSpecialDialog(view: Bun.WebView): Promise<void> {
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

export async function submitGoToSpecialKind(view: Bun.WebView, kind: string): Promise<void> {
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
    `(() => {
      const input = document.querySelector('#go-to-special-${kind}');
      return String(input instanceof HTMLInputElement && input.checked);
    })()`,
    "true",
  );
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

export async function submitGoToSpecialKindWithValueTypes(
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

export async function waitForGoToError(view: Bun.WebView, message: string): Promise<void> {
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

export async function rightClickCell(view: Bun.WebView, row: number, col: number): Promise<void> {
  await waitForGridLayoutReady(view);
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(grid instanceof HTMLCanvasElement)) {
        throw new Error("Missing grid canvas");
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${ROW_HEADER_WIDTH} + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)});
      const clientY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)});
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

export async function clickColumnHeader(view: Bun.WebView, col: number): Promise<void> {
  await dispatchHeaderMouseEvent(view, "column", col, "mousedown", 0);
}

export async function clickRowHeader(view: Bun.WebView, row: number): Promise<void> {
  await dispatchHeaderMouseEvent(view, "row", row, "mousedown", 0);
}

export async function rightClickColumnHeader(view: Bun.WebView, col: number): Promise<void> {
  await dispatchHeaderMouseEvent(view, "column", col, "contextmenu", 2);
}

export async function rightClickRowHeader(view: Bun.WebView, row: number): Promise<void> {
  await dispatchHeaderMouseEvent(view, "row", row, "contextmenu", 2);
}

async function dispatchHeaderMouseEvent(
  view: Bun.WebView,
  axis: "column" | "row",
  index: number,
  eventName: "contextmenu" | "mousedown",
  button: 0 | 2,
): Promise<void> {
  await waitForGridLayoutReady(view);
  await view.evaluate(`(async () => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error("Missing grid root");
      }

      const { getActiveSheet, getCellData, setCellInput } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setActiveCell, setSelection } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setTableColumnTotal } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const sheet = getActiveSheet();
      const axis = ${JSON.stringify(axis)};
      const targetIndex = ${index};
      let offset = 0;
      let size = 0;

      if (axis === "column") {
        for (let col = 0; col < targetIndex; col += 1) {
          if (!sheet.hiddenColumns?.[col]) {
            offset += sheet.columnWidths?.[col] ?? ${DEFAULT_COL_WIDTH};
          }
        }
        size = sheet.hiddenColumns?.[targetIndex] ? 0 : (sheet.columnWidths?.[targetIndex] ?? ${DEFAULT_COL_WIDTH});
      } else {
        for (let row = 0; row < targetIndex; row += 1) {
          if (!sheet.hiddenRows?.[row]) {
            offset += sheet.rowHeights?.[row] ?? ${DEFAULT_ROW_HEIGHT};
          }
        }
        size = sheet.hiddenRows?.[targetIndex] ? 0 : (sheet.rowHeights?.[targetIndex] ?? ${DEFAULT_ROW_HEIGHT});
      }

      const rect = grid.getBoundingClientRect();
      const clientX = axis === "column"
        ? Math.round(rect.left + ${ROW_HEADER_WIDTH} + offset + (size / 2))
        : Math.round(rect.left + (${ROW_HEADER_WIDTH} / 2));
      const clientY = axis === "row"
        ? Math.round(rect.top + ${COL_HEADER_HEIGHT} + offset + (size / 2))
        : Math.round(rect.top + (${COL_HEADER_HEIGHT} / 2));

      const eventInit = {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
        button: ${button},
        buttons: ${button === 2 ? 2 : 1},
      };

      grid.dispatchEvent(new MouseEvent(${JSON.stringify(eventName)}, eventInit));
      if (${JSON.stringify(eventName)} === "mousedown") {
        document.dispatchEvent(new MouseEvent("mouseup", {
          ...eventInit,
          buttons: 0,
        }));
      }
    })()`);
}

export async function rightClickSelector(view: Bun.WebView, selector: string): Promise<void> {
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

export async function rightClickActiveSelection(view: Bun.WebView): Promise<void> {
  await waitForGridLayoutReady(view);
  await view.evaluate(`(async () => {
      const grid = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(grid instanceof HTMLCanvasElement)) {
        throw new Error("Missing grid canvas");
      }

      const { getSpreadsheetStoreDebugSnapshot } = await import("/tests/spreadsheet-store-debug.ts");
      const { getActiveSheet, getCellData, setCellInput } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setActiveCell, setSelection } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const { setTableColumnTotal } = await import("/src/test-utils/spreadsheet-test-commands.ts");
      const state = getSpreadsheetStoreDebugSnapshot();
      const sheet = getActiveSheet();
      const { activeCell } = state.selection;
      const width = sheet.columnWidths?.[activeCell.col] ?? ${DEFAULT_COL_WIDTH};
      const height = sheet.rowHeights?.[activeCell.row] ?? ${DEFAULT_ROW_HEIGHT};
      let x = 0;
      for (let col = 0; col < activeCell.col; col += 1) {
        if (!sheet.hiddenColumns?.[col]) {
          x += sheet.columnWidths?.[col] ?? ${DEFAULT_COL_WIDTH};
        }
      }
      let y = 0;
      for (let row = 0; row < activeCell.row; row += 1) {
        if (!sheet.hiddenRows?.[row] && !sheet.filteredRows?.[row]) {
          y += sheet.rowHeights?.[row] ?? ${DEFAULT_ROW_HEIGHT};
        }
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${ROW_HEADER_WIDTH} + x + (width / 2));
      const clientY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + y + (height / 2));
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

export async function hoverElement(view: Bun.WebView, selector: string): Promise<void> {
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
      const targets = [element, element.parentElement].filter((target) => target instanceof HTMLElement);

      for (const target of targets) {
        target.dispatchEvent(new MouseEvent("mouseenter", init));
        target.dispatchEvent(new MouseEvent("mouseover", init));
        target.dispatchEvent(new MouseEvent("mousemove", init));
      }
    })()`);
}

export async function openSubmenuTrigger(view: Bun.WebView, selector: string): Promise<void> {
  await view.evaluate(`(() => {
      const trigger = document.querySelector(${JSON.stringify(selector)});
      if (!(trigger instanceof HTMLElement)) {
        throw new Error("Missing submenu trigger");
      }

      const rect = trigger.getBoundingClientRect();
      const init = {
        bubbles: true,
        cancelable: true,
        clientX: Math.round(rect.left + (rect.width / 2)),
        clientY: Math.round(rect.top + (rect.height / 2)),
      };
      const targets = [trigger, trigger.parentElement]
        .filter((target) => target instanceof HTMLElement);

      for (const target of targets) {
        target.dispatchEvent(new MouseEvent("mouseenter", init));
        target.dispatchEvent(new MouseEvent("mouseover", init));
        target.dispatchEvent(new MouseEvent("mousemove", init));
      }
    })()`);
}

export async function doubleClickCell(view: Bun.WebView, row: number, col: number): Promise<void> {
  await waitForGridLayoutReady(view);
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(grid instanceof HTMLCanvasElement)) {
        throw new Error("Missing grid canvas");
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${ROW_HEADER_WIDTH} + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)});
      const clientY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)});
      grid.dispatchEvent(new MouseEvent("dblclick", {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
        button: 0,
      }));
    })()`);
}

export async function clickSettingsButton(view: Bun.WebView): Promise<void> {
  for (let attempt = 0; attempt < 100; attempt += 1) {
    const result = await evaluateString(view, `(() => {
      const visibleButton = Array.from(
        document.querySelectorAll('button[aria-label="Settings"]'),
      ).find((entry) => (
        entry instanceof HTMLButtonElement
        && !entry.disabled
        && entry.getBoundingClientRect().width > 0
      ));
      if (visibleButton instanceof HTMLButtonElement) {
        visibleButton.click();
        return 'clicked';
      }

      const compactButton = document.querySelector(
        '[data-testid="toolbar-more-tools-menu"] [data-command-id="settings"]',
      );
      if (compactButton instanceof HTMLButtonElement && !compactButton.disabled) {
        compactButton.click();
        return 'clicked';
      }

      const moreTools = Array.from(
        document.querySelectorAll('button[aria-label="More tools"]'),
      ).find((entry) => (
        entry instanceof HTMLButtonElement
        && !entry.disabled
        && entry.getBoundingClientRect().width > 0
      ));
      if (moreTools instanceof HTMLButtonElement
        && moreTools.getAttribute('aria-expanded') !== 'true') {
        moreTools.click();
      }
      return 'waiting';
    })()`);
    if (result === "clicked") return;
    await Bun.sleep(50);
  }

  throw new Error("Missing visible settings command");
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
