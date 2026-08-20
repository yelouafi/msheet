import { expect, test } from "bun:test";
import { buildDateSerial } from "@msheet/core/temporal";
import {
  captureFailure,
  COL_HEADER_HEIGHT,
  clickCell,
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  origin,
  pressKey,
  rightClickCell,
  rightClickRowHeader,
  ROW_HEADER_WIDTH,
  setCellInputFromStore,
  setSelection,
  waitForExpression,
  waitForFormulaBarValue,
  waitForGridKeyboardClipboardReady,
  waitForGridLayoutReady,
} from "./harness";

async function clickButtonByLabel(view: Bun.WebView, label: string): Promise<void> {
  for (let attempt = 0; attempt < 100; attempt += 1) {
    const result = String(await view.evaluate(`(() => {
      const label = ${JSON.stringify(label)};
      const button = Array.from(document.querySelectorAll("button"))
        .find((entry) => entry.getAttribute("aria-label") === label);
      if (button instanceof HTMLButtonElement) {
        button.click();
        return 'clicked';
      }

      const fieldLabel = label.startsWith('Value Field Settings for ')
        ? label.slice('Value Field Settings for '.length)
        : label.startsWith('Remove ')
          ? label.slice('Remove '.length)
          : null;
      const fieldItem = fieldLabel
        ? Array.from(document.querySelectorAll('[data-pivot-drop-item]'))
          .find((entry) => (
            entry.querySelector('[data-pivot-field-label]')?.textContent?.trim()
              === fieldLabel
          ))
        : null;
      const trigger = fieldItem?.querySelector(
        '[data-testid^="pivot-actions-"]',
      );
      if (trigger instanceof HTMLButtonElement
        && trigger.getAttribute('aria-expanded') !== 'true') {
        trigger.click();
      }
      return trigger instanceof HTMLButtonElement
        ? 'waiting-for-field-action'
        : 'missing';
    })()`));
    if (result === "clicked") return;
    await Bun.sleep(50);
  }
  throw new Error(`Missing button ${label}`);
}

async function clickButtonByText(view: Bun.WebView, text: string): Promise<void> {
  await view.evaluate(`(() => {
    const text = ${JSON.stringify(text)};
    const button = Array.from(document.querySelectorAll("button"))
      .find((entry) => entry.textContent?.trim() === text);
    if (!(button instanceof HTMLButtonElement)) {
      throw new Error(\`Missing button \${text}\`);
    }
    button.click();
  })()`);
}

async function openPageSetupSubmenu(
  view: Bun.WebView,
  submenuId: string,
): Promise<void> {
  await clickButtonByText(view, "File");
  await view.click('[data-testid="app-menu-submenu-file-page-setup"]');
  await view.click(`[data-testid="app-menu-submenu-file-${submenuId}"]`);
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-testid="app-menu-submenu-file-${submenuId}-menu"]'))`,
    "true",
  );
}

async function populateActivePivotWithAutomaticFields(
  view: Bun.WebView,
): Promise<void> {
  await view.evaluate(`(async () => {
    const runtime = await import('/src/store/spreadsheet-runtime.ts');
    const pivotTables = runtime.getSpreadsheetRuntime().session.pivotTables;
    const model = pivotTables.getFieldListReadModel();
    if (!model) throw new Error('Expected an active PivotTable field list');
    for (const field of model.fields) {
      const area = field.isNumeric ? 'values' : 'rows';
      const command = field.addCommands.find((option) => option.area === area)?.command;
      const result = command ? pivotTables.dispatchFieldCommand(command) : null;
      if (!result?.ok) {
        throw new Error(\`Expected \${field.name} to be added to \${area}\`);
      }
    }
  })()`);
}

async function revealChartEditorControl(view: Bun.WebView, testId: string): Promise<void> {
  const changed = String(await view.evaluate(`(() => {
    const control = document.querySelector(${JSON.stringify(`[data-testid="${testId}"]`)});
    const panel = control?.closest('[data-chart-editor-tab-panel]');
    const tabId = panel?.getAttribute('data-chart-editor-tab-panel');
    const tab = tabId
      ? document.querySelector('[data-inspector-tab="' + tabId + '"]')
      : null;
    if (tab instanceof HTMLButtonElement && tab.getAttribute('aria-selected') !== 'true') {
      tab.click();
      return 'changed';
    }
    return 'ready';
  })()`));
  if (changed === "changed") await Bun.sleep(50);
}

async function clickByTestId(view: Bun.WebView, testId: string): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`document.querySelector(${JSON.stringify(`[data-testid="${testId}"]`)})?.scrollIntoView({ block: "center" })`);
  await Bun.sleep(50);
  await view.click(`[data-testid="${testId}"]`);
}

async function setTextInputByTestId(
  view: Bun.WebView,
  testId: string,
  value: string,
): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const value = ${JSON.stringify(value)};
    const input = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(input instanceof HTMLInputElement)) {
      throw new Error(\`Missing text input \${testId}\`);
    }

    input.focus();
    const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value");
    descriptor?.set?.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
  })()`);
}

async function setRangeInputByTestId(
  view: Bun.WebView,
  testId: string,
  value: string,
): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const value = ${JSON.stringify(value)};
    const input = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(input instanceof HTMLInputElement) || input.type !== "range") {
      throw new Error(\`Missing range input \${testId}\`);
    }

    input.focus();
    const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value");
    descriptor?.set?.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
  })()`);
}

async function setSelectValueByTestId(
  view: Bun.WebView,
  testId: string,
  value: string,
): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const value = ${JSON.stringify(value)};
    const select = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(select instanceof HTMLSelectElement)) {
      throw new Error(\`Missing select \${testId}\`);
    }

    select.value = value;
    select.dispatchEvent(new Event("change", { bubbles: true }));
  })()`);
}

async function configurePivotValueField(
  view: Bun.WebView,
  currentCaption: string,
  caption: string,
  showValuesAs: string,
): Promise<void> {
  await clickButtonByLabel(
    view,
    `Value Field Settings for ${currentCaption}`,
  );
  await waitForExpression(
    view,
    `String(!!document.querySelector(
      '[data-testid="pivot-table-value-field-settings-dialog"]',
    ))`,
    "true",
  );
  await setTextInputByTestId(
    view,
    "pivot-table-measure-caption-input",
    caption,
  );
  await setSelectValueByTestId(
    view,
    "pivot-table-show-values-as",
    showValuesAs,
  );
  await view.click('[data-testid="pivot-table-measure-caption-submit"]');
  await waitForExpression(
    view,
    `String(!!document.querySelector(
      '[data-testid="pivot-table-value-field-settings-dialog"]',
    ))`,
    "false",
  );
}

async function pointerDragPivotField(
  view: Bun.WebView,
  sourceTestId: string,
  targetArea: string,
  targetIndex: number,
): Promise<void> {
  await view.evaluate(`(() => {
    const sourceTestId = ${JSON.stringify(sourceTestId)};
    const targetArea = ${JSON.stringify(targetArea)};
    const targetIndex = ${targetIndex};
    const source = document.querySelector(
      \`[data-testid="\${sourceTestId}"]\`,
    );
    const area = document.querySelector(
      \`[data-pivot-drop-area="\${targetArea}"]\`,
    );
    if (!(source instanceof HTMLElement)) {
      throw new Error(\`Missing PivotTable drag source \${sourceTestId}\`);
    }
    if (!(area instanceof HTMLElement)) {
      throw new Error(\`Missing PivotTable drop area \${targetArea}\`);
    }

    const items = Array.from(
      area.querySelectorAll("[data-pivot-drop-item]"),
    );
    const targetItem = items[targetIndex];
    const sourceRect = source.getBoundingClientRect();
    const areaRect = area.getBoundingClientRect();
    const targetRect = targetItem?.getBoundingClientRect();
    const clientX = targetRect
      ? targetRect.left + Math.min(16, targetRect.width / 2)
      : areaRect.left + Math.min(16, areaRect.width / 2);
    const clientY = targetRect
      ? targetRect.top + 1
      : items.length > 0
        ? items[items.length - 1].getBoundingClientRect().bottom + 1
        : areaRect.top + Math.min(16, areaRect.height / 2);
    const pointerId = 84;
    source.dispatchEvent(new PointerEvent("pointerdown", {
      bubbles: true,
      cancelable: true,
      clientX: sourceRect.left + Math.min(8, sourceRect.width / 2),
      clientY: sourceRect.top + Math.min(8, sourceRect.height / 2),
      button: 0,
      buttons: 1,
      isPrimary: true,
      pointerId,
      pointerType: "mouse",
    }));
    area.dispatchEvent(new PointerEvent("pointermove", {
      bubbles: true,
      cancelable: true,
      clientX,
      clientY,
      button: 0,
      buttons: 1,
      isPrimary: true,
      pointerId,
      pointerType: "mouse",
    }));
    area.dispatchEvent(new PointerEvent("pointerup", {
      bubbles: true,
      cancelable: true,
      clientX,
      clientY,
      button: 0,
      buttons: 0,
      isPrimary: true,
      pointerId,
      pointerType: "mouse",
    }));
  })()`);
}

async function clickCheckboxByTestId(
  view: Bun.WebView,
  testId: string,
): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const input = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(input instanceof HTMLInputElement) || input.type !== "checkbox") {
      throw new Error(\`Missing checkbox \${testId}\`);
    }

    input.click();
  })()`);
}

async function setColorInputByTestId(
  view: Bun.WebView,
  testId: string,
  value: string,
): Promise<void> {
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const value = ${JSON.stringify(value)};
    const input = document.querySelector(\`[data-testid="\${testId}"]\`);
    if (!(input instanceof HTMLInputElement) || input.type !== "color") {
      throw new Error(\`Missing color input \${testId}\`);
    }

    const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value");
    descriptor?.set?.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
  })()`);
}

async function pointerDragSheetObjectThroughHitTarget(
  view: Bun.WebView,
  testId: string,
  {
    deltaX = 0,
    deltaY = 0,
    offsetX = 12,
    offsetY = 12,
    previewTestId = testId,
  }: {
    deltaX?: number;
    deltaY?: number;
    offsetX?: number;
    offsetY?: number;
    previewTestId?: string;
  } = {},
): Promise<void> {
  await beginPointerDragSheetObjectThroughHitTarget(view, testId, {
    deltaX,
    deltaY,
    offsetX,
    offsetY,
    previewTestId,
  });
  await finishPointerDragSheetObject(view);
}

async function beginPointerDragSheetObjectThroughHitTarget(
  view: Bun.WebView,
  testId: string,
  {
    deltaX = 0,
    deltaY = 0,
    offsetX = 12,
    offsetY = 12,
    previewTestId = testId,
  }: {
    deltaX?: number;
    deltaY?: number;
    offsetX?: number;
    offsetY?: number;
    previewTestId?: string;
  } = {},
): Promise<void> {
  await view.evaluate(`(() => {
    const testId = ${JSON.stringify(testId)};
    const previewTestId = ${JSON.stringify(previewTestId)};
    const object = Array.from(document.querySelectorAll("[data-testid]"))
      .find((entry) => entry.getAttribute("data-testid") === testId);
    if (!(object instanceof HTMLElement)) {
      throw new Error(\`Missing sheet object \${testId}\`);
    }
    const previewElement = Array.from(document.querySelectorAll("[data-testid]"))
      .find((entry) => entry.getAttribute("data-testid") === previewTestId);
    if (!(previewElement instanceof HTMLElement)) {
      throw new Error(\`Missing sheet object preview target \${previewTestId}\`);
    }

    const rect = object.getBoundingClientRect();
    const previewRect = previewElement.getBoundingClientRect();
    const clientX = Math.round(rect.left + ${offsetX});
    const clientY = Math.round(rect.top + ${offsetY});
    const target = document.elementFromPoint(clientX, clientY);
    if (!(target instanceof Element)) {
      throw new Error(\`Missing hit target for \${testId}\`);
    }

    let hit = target;
    while (hit && hit.getAttribute("data-testid") !== testId) {
      hit = hit.parentElement;
    }
    if (!hit) {
      const label = target.getAttribute("data-testid") ?? target.tagName;
      throw new Error(\`Expected \${testId} to receive the click, got \${label}\`);
    }

    const pointerInit = {
      bubbles: true,
      cancelable: true,
      clientX,
      clientY,
      button: 0,
      buttons: 1,
      pointerId: 9,
      pointerType: "mouse",
      isPrimary: true,
    };

    window.__msheetSheetObjectDrag = {
      clientX,
      clientY,
      deltaX: ${deltaX},
      deltaY: ${deltaY},
      pointerInit,
      previewRect: {
        height: previewRect.height,
        left: previewRect.left,
        top: previewRect.top,
        width: previewRect.width,
      },
      previewTestId,
    };
    target.dispatchEvent(new PointerEvent("pointerdown", pointerInit));
    window.dispatchEvent(new PointerEvent("pointermove", {
      ...pointerInit,
      clientX: clientX + ${deltaX},
      clientY: clientY + ${deltaY},
    }));
  })()`);
}

async function finishPointerDragSheetObject(view: Bun.WebView): Promise<void> {
  await view.evaluate(`(() => {
    const drag = window.__msheetSheetObjectDrag;
    if (!drag) {
      throw new Error("Missing active sheet object drag");
    }

    window.dispatchEvent(new PointerEvent("pointerup", {
      ...drag.pointerInit,
      clientX: drag.clientX + drag.deltaX,
      clientY: drag.clientY + drag.deltaY,
      buttons: 0,
    }));
    delete window.__msheetSheetObjectDrag;
  })()`);
}

test("loads the spreadsheet and handles basic real-browser interactions", async () => {
  await ensureWebviewTmpDir();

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

test("keeps the shift-arrow selection focus in view", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 800,
    height: 420,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await waitForGridKeyboardClipboardReady(view);

    await view.evaluate(`(async () => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }
      grid.focus();
      for (let index = 0; index < 30; index += 1) {
        const init = {
          key: 'ArrowDown',
          code: 'ArrowDown',
          shiftKey: true,
          repeat: index > 0,
          bubbles: true,
          cancelable: true,
        };
        grid.dispatchEvent(new KeyboardEvent('keydown', init));
        grid.dispatchEvent(new KeyboardEvent('keyup', init));
        await new Promise(requestAnimationFrame);
      }
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const session = binding.getSpreadsheetSessionRuntimeBinding().session;
        const state = session.getState();
        return JSON.stringify({
          active: state.selection.activeCell,
          end: state.selection.ranges.at(-1)?.end ?? null,
          focus: session.selection.getFocusCell(),
        });
      })()`,
      JSON.stringify({
        active: { row: 0, col: 0 },
        end: { row: 30, col: 0 },
        focus: { row: 30, col: 0 },
      }),
    );
    await view.evaluate(`new Promise((resolve) => {
      requestAnimationFrame(() => requestAnimationFrame(resolve));
    })`);

    await clickCell(view, 0, 0);
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const row = binding.getSpreadsheetSessionRuntimeBinding()
          .session.getState().selection.activeCell.row;
        return String(row > 0);
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-shift-arrow-scroll-failure",
    );
    throw new Error(
      `Shift-arrow scroll WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("previews, edits, commits, persists, and localizes AutoSum suggestions", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 1, 0, "20");
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setActiveCell({ row: 2, col: 0 });
    })()`);

    await view.click('button[aria-label="AutoSum options"]');
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="toolbar-formula-suggestion-menu"]');
        if (!(menu instanceof HTMLElement)) return '';
        const rect = menu.getBoundingClientRect();
        const active = document.activeElement;
        return JSON.stringify({
          active: active instanceof HTMLElement ? active.textContent?.trim() ?? '' : '',
          fitsLeft: rect.left >= 8,
          fitsRight: rect.right <= window.innerWidth - 8,
        });
      })()`,
      '{"active":"AutoSumAlt+=","fitsLeft":true,"fitsRight":true}',
    );
    await pressKey(view, "End");
    await waitForExpression(
      view,
      `document.activeElement?.textContent?.trim() ?? ''`,
      "Max",
    );
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `JSON.stringify({
        menuClosed: !document.querySelector('[data-testid="toolbar-formula-suggestion-menu"]'),
        triggerFocused: document.activeElement?.getAttribute('aria-label') === 'AutoSum options',
      })`,
      '{"menuClosed":true,"triggerFocused":true}',
    );

    await view.click('[data-command-id="formula-suggestion-sum"]');
    await waitForFormulaBarValue(view, "=SUM(A1:A2)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const { session } = binding.getSpreadsheetSessionRuntimeBinding();
        const sheetId = session.getState().activeSheetId;
        return String(binding.getSpreadsheetSessionRuntimeBinding().session
          && !session.formulaSuggestions.getSuggestion('sum').enabled
          && !((await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime()
            .engine.createPersistedState().sheets[sheetId]?.cells?.['2,0']));
      })()`,
      "true",
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await view.evaluate(`(() => {
      const input = document.querySelector('textarea[aria-label="Formula bar"]');
      if (!(input instanceof HTMLTextAreaElement)) throw new Error('Missing formula bar');
      const value = '=AVERAGE(A1:A2)';
      const descriptor = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value');
      descriptor?.set?.call(input, value);
      input.setSelectionRange(value.length, value.length);
      input.dispatchEvent(new InputEvent('input', {
        bubbles: true,
        cancelable: true,
        inputType: 'insertText',
        data: value,
      }));
    })()`);
    await waitForFormulaBarValue(view, "=AVERAGE(A1:A2)");
    await pressKey(view, "Enter");

    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        const cell = runtime.engine.getCellData(sheetId, 2, 0);
        return JSON.stringify({
          input: cell?.input ?? '',
          value: cell?.value?.value ?? cell?.value ?? null,
        });
      })()`,
      '{"input":"=AVERAGE(A1:A2)","value":15}',
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        return data.sheets?.[sheetId]?.cells?.['2,0']?.input ?? '';
      })()`,
      "=AVERAGE(A1:A2)",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return String(!runtime.engine.getCellData(sheetId, 2, 0));
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return runtime.engine.getCellData(sheetId, 2, 0)?.input ?? '';
      })()`,
      "=AVERAGE(A1:A2)",
    );

    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setSettings({ locale: 'fr-FR', functionLanguage: 'fr' });
      commands.setActiveCell({ row: 3, col: 0 });
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: '≠', code: 'Equal', altKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForFormulaBarValue(view, "=SOMME(A1:A3)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await pressKey(view, "Escape");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autosum-suggestion-failure");
    throw new Error(
      `AutoSum suggestion WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("inserts and deletes cells through dialogs and the context menu with persisted history", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 1, 0, "20");
    await setCellInputFromStore(view, 0, 2, "=A1");
    await setSelection(view, 0, 0, 0, 0);

    await clickButtonByText(view, "Insert");
    await view.click('[data-testid="app-menu-submenu-insert-cells"]');
    await view.click('[data-command-id="insert-cells"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"] h2')?.textContent?.trim() ?? ''`,
      "Insert cells",
    );
    await waitForExpression(
      view,
      `JSON.stringify(Array.from(document.querySelectorAll(
        '[role="dialog"] input[type="radio"]',
      )).map((input) => input.closest('label')?.textContent?.trim() ?? ''))`,
      '["Shift cells right","Shift cells down","Entire row","Entire column"]',
    );
    await view.click('input[type="radio"][value="down"]');
    await view.click('[role="dialog"] button[type="submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        const formula = runtime.engine.getCellData(sheetId, 0, 2)?.input ?? '';
        const moved = runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '';
        const blank = !runtime.engine.getCellData(sheetId, 0, 0);
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedMoved = persisted?.sheets?.[sheetId]?.cells?.['1,0']?.input ?? '';
        return JSON.stringify({ blank, formula, moved, persistedMoved });
      })()`,
      '{"blank":true,"formula":"=A2","moved":"10","persistedMoved":"10"}',
    );

    await rightClickCell(view, 0, 0);
    await view.click('[data-testid="grid-context-menu-delete-cells-up"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        const first = runtime.engine.getCellData(sheetId, 0, 0)?.input ?? '';
        const second = runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '';
        const formula = runtime.engine.getCellData(sheetId, 0, 2)?.input ?? '';
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedFirst = persisted?.sheets?.[sheetId]?.cells?.['0,0']?.input ?? '';
        return JSON.stringify({ first, formula, persistedFirst, second });
      })()`,
      '{"first":"10","formula":"=A1","persistedFirst":"10","second":"20"}',
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return JSON.stringify({
          blank: !runtime.engine.getCellData(sheetId, 0, 0),
          moved: runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '',
        });
      })()`,
      '{"blank":true,"moved":"10"}',
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return JSON.stringify({
          first: runtime.engine.getCellData(sheetId, 0, 0)?.input ?? '',
          formula: runtime.engine.getCellData(sheetId, 0, 2)?.input ?? '',
          second: runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '',
        });
      })()`,
      '{"first":"10","formula":"=A1","second":"20"}',
    );

    await setSelection(view, 0, 0, 1, 0);
    await clickButtonByText(view, "Insert");
    await view.click('[data-testid="app-menu-submenu-insert-cells"]');
    await view.click('[data-command-id="insert-cells"]');
    await view.click('input[type="radio"][value="entireRow"]');
    await view.click('[role="dialog"] button[type="submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const selection = runtime.session.getState().selection.ranges[0];
        return JSON.stringify({
          firstBlank: !runtime.engine.getCellData(sheetId, 0, 0),
          secondBlank: !runtime.engine.getCellData(sheetId, 1, 0),
          movedFirst: runtime.engine.getCellData(sheetId, 2, 0)?.input ?? '',
          movedFormula: runtime.engine.getCellData(sheetId, 2, 2)?.input ?? '',
          movedSecond: runtime.engine.getCellData(sheetId, 3, 0)?.input ?? '',
          persistedFirst: persisted?.sheets?.[sheetId]?.cells?.['2,0']?.input ?? '',
          selection: selection
            ? [
              selection.start.row,
              selection.start.col,
              selection.end.row,
              selection.end.col,
            ].join(',')
            : '',
        });
      })()`,
      '{"firstBlank":true,"secondBlank":true,"movedFirst":"10","movedFormula":"=A3","movedSecond":"20","persistedFirst":"10","selection":"0,0,1,0"}',
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return JSON.stringify({
          first: runtime.engine.getCellData(sheetId, 0, 0)?.input ?? '',
          formula: runtime.engine.getCellData(sheetId, 0, 2)?.input ?? '',
          second: runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '',
        });
      })()`,
      '{"first":"10","formula":"=A1","second":"20"}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-cell-shift-failure");
    throw new Error(
      `Cell shift WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("disables insert and delete cell entry points inside a generated PivotTable", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    const source = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < source.length; row += 1) {
      for (let col = 0; col < source[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, source[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await view.evaluate(`(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const created = runtime.session.pivotTables.createFromSelection(undefined, {
        initialFieldPlacement: 'automatic',
      });
      if (!created.ok) throw new Error('Expected PivotTable creation to succeed');
      runtime.session.sheets.setActiveSheet(created.pivotTable.sheetId);
      const region = runtime.engine.getPivotTableResultState(created.pivotTable.id)?.region;
      if (!region) throw new Error('Expected a generated PivotTable region');
      runtime.session.selection.setActiveCell({
        row: region.range.start.row + 1,
        col: region.range.start.col + 1,
      });
    })()`);
    await waitForGridLayoutReady(view);

    await clickButtonByText(view, "Insert");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menu"][aria-label="Insert"]'))`,
      "true",
    );
    await view.click('[data-testid="app-menu-submenu-insert-cells"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-command-id="insert-cells"]') instanceof HTMLButtonElement
        && document.querySelector('[data-command-id="insert-cells"]').disabled)`,
      "true",
    );
    await pressKey(view, "Escape");
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!document.querySelector('#app-menu-insert'))`,
      "true",
    );
    await view.click('[role="menuitem"][aria-controls="app-menu-edit"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('#app-menu-edit'))`,
      "true",
    );
    await view.click('[data-testid="app-menu-submenu-edit-delete"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="app-menu-submenu-edit-delete-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const insertDialog = runtime.session.structural.getInsertCellsDialogReadModel();
        const deleteDialog = runtime.session.structural.getDeleteCellsDialogReadModel();
        const deleteCommand = document.querySelector('[data-command-id="delete-cells"]');
        return JSON.stringify({
          deleteDialogEnabled: deleteDialog.enabled,
          deleteOptionsEnabled: deleteDialog.options.some((option) => option.enabled),
          editDeleteDisabled: deleteCommand instanceof HTMLButtonElement
            ? deleteCommand.disabled
            : null,
          insertDialogEnabled: insertDialog.enabled,
          insertOptionsEnabled: insertDialog.options.some((option) => option.enabled),
        });
      })()`,
      '{"deleteDialogEnabled":false,"deleteOptionsEnabled":false,"editDeleteDisabled":true,"insertDialogEnabled":false,"insertOptionsEnabled":false}',
    );

    await pressKey(view, "Escape");
    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("insert cells");
    await waitForExpression(
      view,
      `String(document.querySelector('[role="option"][data-command-id="insert-cells"]') instanceof HTMLButtonElement
        && document.querySelector('[role="option"][data-command-id="insert-cells"]').disabled)`,
      "true",
    );
    await pressKey(view, "Escape");
    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("delete cells");
    await waitForExpression(
      view,
      `String(document.querySelector('[role="option"][data-command-id="delete-cells"]') instanceof HTMLButtonElement
        && document.querySelector('[role="option"][data-command-id="delete-cells"]').disabled)`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-cell-shift-availability-failure",
    );
    throw new Error(
      `PivotTable cell-shift availability WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("publishes held-arrow navigation throughout the key-repeat run", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 800,
    height: 420,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await waitForGridKeyboardClipboardReady(view);

    const result = JSON.parse(await view.evaluate(`(async () => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      const label = document.querySelector('[data-testid="active-cell-label"]');
      if (!(grid instanceof HTMLElement) || !(label instanceof HTMLInputElement)) {
        throw new Error('Missing grid or active-cell label');
      }

      grid.focus();
      const observedLabels = new Set([label.value]);
      let monitoring = true;
      const monitor = () => {
        observedLabels.add(label.value);
        if (monitoring) requestAnimationFrame(monitor);
      };
      requestAnimationFrame(monitor);

      for (let index = 0; index < 12; index += 1) {
        const init = {
          key: 'ArrowDown',
          code: 'ArrowDown',
          repeat: index > 0,
          bubbles: true,
          cancelable: true,
        };
        grid.dispatchEvent(new KeyboardEvent('keydown', init));
        grid.dispatchEvent(new KeyboardEvent('keyup', init));
        await new Promise((resolve) => setTimeout(resolve, 30));
      }
      await new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      monitoring = false;
      observedLabels.add(label.value);
      return JSON.stringify({
        distinctLabels: observedLabels.size,
        finalLabel: label.value,
      });
    })()`));

    expect(result).toEqual({
      distinctLabels: expect.any(Number),
      finalLabel: "A13",
    });
    expect(result.distinctLabels).toBeGreaterThanOrEqual(6);
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-held-arrow-navigation-failure",
    );
    throw new Error(
      `Held-arrow navigation WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("polishes global spreadsheet navigation in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("zoom in");
    await waitForExpression(
      view,
      `document.querySelector('[role="option"]')?.textContent?.includes('Zoom in') ?? false`,
      "true",
    );
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('button')).find((button) => button.getAttribute('aria-label') === 'Reset zoom to 100%')?.textContent?.trim() ?? ''`,
      "110%",
    );
    await waitForExpression(
      view,
      `(() => {
        const layer = document.querySelector('[data-testid="grid-interaction-layer"]');
        return layer instanceof HTMLElement
          ? layer.style.top
          : '';
      })()`,
      "26.4px",
    );

    await clickButtonByLabel(view, "Expand formula bar");
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="formula-bar"]')?.getBoundingClientRect().height ?? 0)`,
      "96",
    );

    await clickButtonByLabel(view, "Find");
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-modal') ?? ''`,
      "false",
    );
    await clickCell(view, 1, 1);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B2",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[role="dialog"]')?.getAttribute('aria-modal') === 'false')`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-global-polish-failure");
    throw new Error(
      `Global polish WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("previews prepared spreadsheet pages and invokes browser printing", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "Quarter");
    await setCellInputFromStore(view, 0, 1, "Summary");
    await setCellInputFromStore(view, 1, 0, "Q1");
    await setCellInputFromStore(view, 1, 1, "1250");
    await setCellInputFromStore(view, 10, 10, "Outside print area");
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setSelection({ row: 0, col: 1 }, { row: 0, col: 2 });
      commands.dispatchToolbarMergeCommand({ kind: 'mergeSelection', mode: 'all' });
      commands.dispatchToolbarBorderCommand({ kind: 'applyBorderPreset', preset: 'outer' });
      commands.setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
      commands.addGreaterThanConditionalFormatRule(1000, {
        bgColor: '#fef3c7',
        textColor: '#92400e',
        bold: true,
      });
    })()`);
    await setSelection(view, 0, 0, 1, 2);
    await openPageSetupSubmenu(view, "print-area");
    await view.click('[data-command-id="set-print-area-from-selection"]');
    await setSelection(view, 0, 0, 0, 0);
    await openPageSetupSubmenu(view, "repeat-titles");
    await view.click('[data-command-id="set-repeat-title-rows"]');
    await openPageSetupSubmenu(view, "repeat-titles");
    await view.click('[data-command-id="set-repeat-title-columns"]');
    await setSelection(view, 1, 1, 1, 1);
    await openPageSetupSubmenu(view, "page-breaks");
    await view.click('[data-command-id="add-row-page-break"]');
    await openPageSetupSubmenu(view, "page-breaks");
    await view.click('[data-command-id="add-column-page-break"]');
    await view.evaluate(`(() => {
      window.print = () => {
        document.documentElement.dataset.printInvoked = 'true';
      };
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p',
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      window.print = () => {
        document.documentElement.dataset.printInvoked = 'true';
      };
      const button = document.querySelector('[data-testid="print-browser-button"]');
      if (!(button instanceof HTMLButtonElement)) throw new Error('Missing browser print button');
      button.click();
    })()`);
    await waitForExpression(
      view,
      `document.documentElement.dataset.printInvoked ?? ''`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-preview-page"]').length)`,
      "4",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="print-area-reference"]')?.textContent?.trim() ?? ''`,
      "A1:C2",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="print-preview"]')?.textContent?.includes('Outside print area') ?? false)`,
      "false",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="manual-page-break-indicator"]').length)`,
      "4",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="repeat-title-rows-reference"]')?.textContent?.trim() ?? ''`,
      "1",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="repeat-title-columns-reference"]')?.textContent?.trim() ?? ''`,
      "A",
    );
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid="print-preview-page"]')).filter((page) => page.textContent?.includes('Quarter')).length)`,
      "4",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-merged="true"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-merged="true"]')?.textContent?.trim() ?? ''`,
      "Summary",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-border"]').length > 0)`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const cell = Array.from(document.querySelectorAll('[data-testid="print-preview-page"] div'))
          .find((entry) => entry.textContent?.trim() === '1250');
        return cell instanceof HTMLElement ? getComputedStyle(cell).backgroundColor : '';
      })()`,
      "rgb(254, 243, 199)",
    );
    await view.evaluate(`document.querySelector('[data-testid="header-left-field-kind"]')
      ?.scrollIntoView({ block: 'center' })`);
    await setSelectValueByTestId(view, "header-left-field-kind", "text");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="header-left-custom-text"]'))`,
      "true",
    );
    await setTextInputByTestId(view, "header-left-custom-text", "Quarterly report");
    await Bun.sleep(50);
    await view.evaluate(`document.querySelector('[data-testid="header-left-custom-text"]')?.blur()`);
    await setSelectValueByTestId(view, "footer-center-field-kind", "page-number");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-header-left"]').length)`,
      "4",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-footer-center"]')).map((item) => item.textContent?.trim()).join(',')`,
      "1,2,3,4",
    );
    await clickByTestId(view, "header-footer-clear");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="print-header-"], [data-testid^="print-footer-"]').length)`,
      "0",
    );
    await clickByTestId(view, "repeat-titles-clear");
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid="print-preview-page"]')).filter((page) => page.textContent?.includes('Quarter')).length)`,
      "1",
    );
    await clickByTestId(view, "print-area-clear");
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="print-preview"]')?.textContent?.includes('Outside print area') ?? false)`,
      "true",
    );
    await clickByTestId(view, "manual-page-breaks-clear");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="manual-page-break-indicator"]').length)`,
      "0",
    );
    await view.evaluate(`(() => {
      const select = document.querySelector('[data-testid="print-orientation"]');
      if (!(select instanceof HTMLSelectElement)) throw new Error('Missing print orientation');
      select.value = 'landscape';
      select.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="print-preview-page"]')?.getAttribute('style')?.includes('297mm') ? 'true' : 'false'`,
      "true",
    );
    await view.evaluate(`document.querySelector('[data-testid="print-gridlines"]')
      ?.scrollIntoView({ block: 'center' })`);
    await view.click('[data-testid="print-gridlines"]');
    await view.click('[data-testid="print-headings"]');
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-preview-failure");
    throw new Error(
      `Print preview WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 30_000);

test("keeps print preview accessible and usable with frozen panes", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 800,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setCellInput(0, 0, 'Frozen header');
      commands.setCellInput(1, 1, 'Printable body');
      commands.setSelection({ row: 1, col: 1 }, { row: 1, col: 1 });
      if (!commands.dispatchToolbarFreezePaneCommand({ kind: 'freezePanesAtActiveCell' })) {
        throw new Error('Expected panes to freeze');
      }
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p',
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Close print preview",
    );
    await waitForExpression(
      view,
      `(() => {
        const preview = document.querySelector('[data-testid="print-preview"]');
        if (!(preview instanceof HTMLElement)) return 'missing';
        const headerCount = Array.from(preview.querySelectorAll('[data-testid="print-cell-text"] span'))
          .filter((entry) => entry.textContent?.trim() === 'Frozen header').length;
        const bodyCount = Array.from(preview.querySelectorAll('[data-testid="print-cell-text"] span'))
          .filter((entry) => entry.textContent?.trim() === 'Printable body').length;
        const rows = preview.querySelector('[data-testid="repeat-title-rows-reference"]')
          ?.textContent?.trim();
        const columns = preview.querySelector('[data-testid="repeat-title-columns-reference"]')
          ?.textContent?.trim();
        return JSON.stringify({ headerCount, bodyCount, rows, columns });
      })()`,
      JSON.stringify({ headerCount: 1, bodyCount: 1, rows: "None", columns: "None" }),
    );
    await view.evaluate(`(() => {
      const dialog = document.querySelector('[data-testid="print-preview"]');
      if (!(dialog instanceof HTMLElement)) throw new Error('Missing print preview');
      const focusable = Array.from(dialog.querySelectorAll([
        'button:not([disabled])',
        'input:not([disabled])',
        'select:not([disabled])',
        'textarea:not([disabled])',
      ].join(',')));
      const last = focusable[focusable.length - 1];
      if (!(last instanceof HTMLElement)) throw new Error('Missing last print control');
      last.focus();
      last.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'Tab',
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Close print preview",
    );
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-frozen-focus-failure");
    throw new Error(
      `Frozen-pane print/focus WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("prints table styles and explicit overflow, clip, and wrap text lanes", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      const sheetId = session.getState().activeSheetId;
      [
        ['Region', 'Amount'],
        ['North', '1250'],
      ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
        commands.setCellInput(rowIndex, colIndex, value);
      }));
      commands.setSelection({ row: 0, col: 0 }, { row: 1, col: 1 });
      if (!session.tables.createFromSelection({ name: 'PrintTable' })) {
        throw new Error('Expected print table creation to succeed');
      }
      engine.setCellInput(sheetId, 3, 0, 'A long value that overflows');
      engine.setCellInput(sheetId, 3, 3, 'Blocker');
      engine.setCellInput(sheetId, 4, 0, 'A long clipped value');
      engine.setCellInput(sheetId, 5, 0, 'A long wrapped value');
      session.selection.setRange({ row: 4, col: 0 }, { row: 4, col: 0 });
      session.toolbar.formatSelectedCells({ wrapStyle: 'clip' });
      session.selection.setRange({ row: 5, col: 0 }, { row: 5, col: 0 });
      session.toolbar.formatSelectedCells({ wrapStyle: 'wrap' });
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const cell = Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
          .find((entry) => entry.textContent?.trim() === 'Region');
        return cell instanceof HTMLElement
          ? cell.getAttribute('data-structured-style') + ':' + getComputedStyle(cell).backgroundColor
          : '';
      })()`,
      "table:rgb(31, 95, 122)",
    );
    await waitForExpression(
      view,
      `(() => {
        const cell = Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
          .find((entry) => entry.textContent?.trim() === 'A long value that overflows');
        const clip = cell?.querySelector('[data-testid="print-cell-text-clip"]');
        return String(cell instanceof HTMLElement && clip instanceof HTMLElement
          && Number.parseFloat(clip.style.width) > Number.parseFloat(cell.style.width));
      })()`,
      "true",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
        .filter((entry) => entry.textContent?.trim() === 'A long clipped value')[0]
        ?.getAttribute('data-wrap-style') ?? ''`,
      "clip",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
        .filter((entry) => entry.textContent?.trim() === 'A long wrapped value')[0]
        ?.getAttribute('data-wrap-style') ?? ''`,
      "wrap",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-table-text-layout-failure");
    throw new Error(
      `Table print WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("prints conditional-format data bars with direction, axes, and hidden values", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setCellInput(0, 0, '-100');
      commands.setCellInput(0, 1, '200');
      commands.setSelection({ row: 0, col: 0 }, { row: 0, col: 1 });
      if (!commands.addConditionalFormatRule({
        type: 'dataBar',
        color: '#2563eb',
        negativeColor: '#dc2626',
        axisColor: '#111827',
        showValue: false,
      }, {})) {
        throw new Error('Expected print data-bar rule creation to succeed');
      }
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-data-bar"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-data-bar-axis"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-data-bar"]'))
        .map((bar) => bar.getAttribute('data-direction')).sort().join(',')`,
      "negative,positive",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="print-data-bar"]'))
        .map((bar) => getComputedStyle(bar).backgroundColor).sort().join(',')`,
      "rgb(220, 38, 38),rgb(37, 99, 235)",
    );
    await waitForExpression(
      view,
      `String(!document.querySelector('[data-testid="print-preview"]')?.textContent?.includes('-100')
        && !document.querySelector('[data-testid="print-preview"]')?.textContent?.includes('200'))`,
      "true",
    );
    await captureFailure(view, "conditional-format-print-preview");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-data-bar-failure");
    throw new Error(
      `Conditional-format print WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("prints anchored charts and warns visibly for unsupported slicers", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      const sheetId = session.getState().activeSheetId;
      [
        ['Month', 'Sales'],
        ['Jan', '100'],
        ['Feb', '200'],
      ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
        commands.setCellInput(rowIndex, colIndex, value);
      }));
      commands.setSelection({ row: 0, col: 0 }, { row: 2, col: 1 });
      const chart = session.sheetObjects.createChartFromSelection({
        cell: { row: 4, col: 0 }, width: 300, height: 180,
      });
      if (!chart) throw new Error('Expected print chart creation to succeed');

      const sourceId = 'webview-print-slicer-source';
      engine.addPivotSource({
        id: sourceId,
        kind: 'range',
        revision: 1,
        refreshPolicy: 'manual',
        sheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
        fieldIds: [sourceId + ':field:1', sourceId + ':field:2'],
      });
      const pivot = engine.createPivotTable({
        sourceId,
        sheetId,
        anchor: { row: 12, col: 0 },
        definition: {
          rowFieldIds: [sourceId + ':field:1'],
          columnFieldIds: [],
          filters: [],
          measures: [{
            id: 'sales-sum',
            sourceFieldId: sourceId + ':field:2',
            caption: 'Sum of Sales',
            summarizeBy: 'sum',
          }],
        },
      });
      if (!pivot.ok) throw new Error('Expected print PivotTable creation to succeed');
      const slicer = engine.createPivotSlicerSheetObject(sheetId, {
        anchor: { cell: { row: 8, col: 3 }, width: 180, height: 120 },
        fieldId: sourceId + ':field:1',
        pivotTableId: pivot.pivotTable.id,
      });
      if (!slicer) throw new Error('Expected print slicer creation to succeed');

      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-sheet-object"][data-object-kind="chart"] [data-chart-kind="column"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-sheet-object"] [data-testid^="chart-bar-"]').length > 0)`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="print-unsupported-object"]').length)`,
      "1",
    );
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid="print-warning"]'))
        .some((warning) => warning.getAttribute('data-warning-kind') === 'unsupported-sheet-object'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="print-warnings"]')?.textContent?.includes('cannot be printed yet') ?? false)`,
      "true",
    );
    await captureFailure(view, "floating-object-print-preview");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-floating-object-failure");
    throw new Error(
      `Floating-object print WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("prints generated PivotTable results with their semantic palette", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { session } = runtime.getSpreadsheetRuntime();
      [
        ['Region', 'Units', 'Sales'],
        ['East', '2', '20'],
        ['West', '3', '30'],
      ].forEach((row, rowIndex) => row.forEach((value, colIndex) => {
        commands.setCellInput(rowIndex, colIndex, value);
      }));
      commands.setSelection({ row: 0, col: 0 }, { row: 2, col: 2 });
      const created = session.pivotTables.dispatchCreateCommand({
        kind: 'createPivotTableFromSelection',
        destination: { kind: 'newSheet' },
        initialFieldPlacement: 'automatic',
      });
      if (!created.ok) throw new Error('Expected PivotTable creation to succeed');
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-structured-style="pivot-table"]').length > 0)`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const cell = Array.from(document.querySelectorAll('[data-testid="print-cell"]'))
          .find((entry) => entry.textContent?.trim() === 'Sum of Units');
        return cell instanceof HTMLElement
          ? getComputedStyle(cell).backgroundColor
          : '';
      })()`,
      "rgb(217, 234, 211)",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="print-preview"]')?.textContent?.includes('East') ?? false)`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-print-pivot-table-failure");
    throw new Error(
      `PivotTable print WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("downloads, edits, and safely reopens portable native workbooks", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "Portable original");
    await setCellInputFromStore(view, 0, 1, "=1+2");
    await view.evaluate(`(() => {
      globalThis.__nativeDownloads = [];
      URL.createObjectURL = (blob) => {
        const index = globalThis.__nativeDownloads.length;
        globalThis.__nativeDownloads.push({ blob, download: '', href: 'blob:native-' + index });
        return 'blob:native-' + index;
      };
      URL.revokeObjectURL = () => {};
      HTMLAnchorElement.prototype.click = function () {
        const entry = globalThis.__nativeDownloads.at(-1);
        if (entry) {
          entry.download = this.download;
          entry.href = this.href;
        }
      };
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 's',
        ctrlKey: true,
        shiftKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(globalThis.__nativeDownloads?.length ?? 0)`,
      "1",
    );
    await waitForExpression(
      view,
      `(async () => {
        const entry = globalThis.__nativeDownloads?.[0];
        if (!entry) return '';
        const envelope = JSON.parse(await entry.blob.text());
        const sheetId = envelope.document.sheetOrder[0];
        return JSON.stringify({
          download: entry.download,
          format: envelope.format,
          formula: envelope.document.sheets[sheetId].cells['0,1'].input,
          value: envelope.document.sheets[sheetId].cells['0,0'].input,
          version: envelope.version,
        });
      })()`,
      JSON.stringify({
        download: "Untitled spreadsheet.msheet",
        format: "msheet",
        formula: "=1+2",
        value: "Portable original",
        version: 1,
      }),
    );

    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'n', ctrlKey: true, bubbles: true, cancelable: true,
    }))`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        return JSON.stringify({
          input: engine.getCellData(sheetId, 0, 0)?.input ?? null,
          name: document.querySelector('[data-testid="workbook-name"]')?.textContent ?? '',
        });
      })()`,
      JSON.stringify({ input: null, name: "Untitled spreadsheet" }),
    );

    await view.evaluate(`(async () => {
      const display = await import('/src/store/display-language-model.ts');
      display.setDisplayLanguage('fr');
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      const entry = globalThis.__nativeDownloads?.[0];
      if (!(input instanceof HTMLInputElement) || !entry) throw new Error('Missing native input');
      const file = new File([await entry.blob.text()], 'Quarterly.msheet', {
        type: 'application/vnd.msheet+json',
      });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const display = await import('/src/store/display-language-model.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        return JSON.stringify({
          displayLanguage: display.getDisplayLanguage(),
          input: engine.getCellData(sheetId, 0, 0)?.input ?? null,
          name: document.querySelector('[data-testid="workbook-name"]')?.textContent ?? '',
        });
      })()`,
      JSON.stringify({
        displayLanguage: "fr",
        input: "Portable original",
        name: "Quarterly",
      }),
    );

    await setCellInputFromStore(view, 0, 0, "Portable edited");
    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 's', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true,
    }))`);
    await waitForExpression(
      view,
      `String(globalThis.__nativeDownloads?.length ?? 0)`,
      "2",
    );
    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'n', ctrlKey: true, bubbles: true, cancelable: true,
    }))`);
    await view.evaluate(`(async () => {
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      const entry = globalThis.__nativeDownloads?.[1];
      if (!(input instanceof HTMLInputElement) || !entry) throw new Error('Missing second download');
      const file = new File([await entry.blob.text()], 'Roundtrip.msheet', {
        type: 'application/vnd.msheet+json',
      });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        return JSON.stringify({
          download: globalThis.__nativeDownloads?.[1]?.download ?? '',
          input: engine.getCellData(sheetId, 0, 0)?.input ?? null,
          name: document.querySelector('[data-testid="workbook-name"]')?.textContent ?? '',
        });
      })()`,
      JSON.stringify({
        download: "Quarterly.msheet",
        input: "Portable edited",
        name: "Roundtrip",
      }),
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      globalThis.__runtimeBeforeMalformed = runtime.getSpreadsheetRuntime().id;
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      if (!(input instanceof HTMLInputElement)) throw new Error('Missing native input');
      const file = new File(['{'], 'broken.msheet', { type: 'application/vnd.msheet+json' });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const display = await import('/src/store/display-language-model.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        const recovery = JSON.parse(localStorage.getItem('msheet-data') ?? 'null');
        return JSON.stringify({
          displayLanguage: display.getDisplayLanguage(),
          input: engine.getCellData(sheetId, 0, 0)?.input ?? null,
          recoveryInput: recovery?.sheets?.[recovery.sheetOrder?.[0]]?.cells?.['0,0']?.input ?? null,
          runtimeUnchanged: runtime.getSpreadsheetRuntime().id === globalThis.__runtimeBeforeMalformed,
          hasError: !!document.querySelector('[role="alert"]'),
        });
      })()`,
      JSON.stringify({
        displayLanguage: "fr",
        input: "Portable edited",
        recoveryInput: "Portable edited",
        runtimeUnchanged: true,
        hasError: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-native-workbook-failure");
    throw new Error(
      `Native workbook WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("authors and safely activates hyperlinks in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 800,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await clickCell(view, 0, 0);
    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'k', code: 'KeyK', ctrlKey: true, bubbles: true, cancelable: true,
    }))`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="hyperlink-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(view, "hyperlink-display-text", "Documentation");
    await setTextInputByTestId(view, "hyperlink-target", "example.com/guide");
    await setTextInputByTestId(view, "hyperlink-tooltip", "Open the guide");
    await view.click('[data-testid="hyperlink-save"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const cell = engine.getCellData(session.getState().activeSheetId, 0, 0);
        return JSON.stringify({ input: cell?.input, hyperlink: cell?.hyperlink });
      })()`,
      JSON.stringify({
        input: "Documentation",
        hyperlink: {
          kind: "external",
          target: "https://example.com/guide",
          display: "Documentation",
          tooltip: "Open the guide",
        },
      }),
    );

    await view.evaluate(`(() => {
      window.__msheetOpenedLinks = [];
      window.open = (url, target, features) => {
        window.__msheetOpenedLinks.push({ url: String(url), target, features });
        return null;
      };
    })()`);
    await clickCell(view, 0, 0);
    await waitForExpression(view, `JSON.stringify(window.__msheetOpenedLinks)`, "[]");
    await rightClickCell(view, 0, 0);
    await view.click('[data-testid="grid-context-menu-activate-hyperlink"]');
    const openedLinks = JSON.stringify([{
      url: "https://example.com/guide",
      target: "_blank",
      features: "noopener,noreferrer",
    }]);
    await waitForExpression(
      view,
      `JSON.stringify(window.__msheetOpenedLinks)`,
      openedLinks,
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      engine.setCellHyperlink(session.getState().activeSheetId, 0, 0, {
        kind: 'external', target: 'javascript:alert(1)',
      });
    })()`);
    await rightClickCell(view, 0, 0);
    await view.click('[data-testid="grid-context-menu-activate-hyperlink"]');
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[role="alert"]'))
        .some((element) => element.textContent?.includes('blocked')))`,
      "true",
    );
    expect(String(await view.evaluate(`JSON.stringify(window.__msheetOpenedLinks)`)))
      .toBe(openedLinks);
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-hyperlink-failure");
    throw new Error(
      `Bun WebView hyperlink test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("manages and navigates a worksheet-scoped named range in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await clickByTestId(view, "add-sheet-button");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab"]').length)`,
      "2",
    );
    await view.evaluate(`(() => {
      const firstSheet = document.querySelectorAll('[data-testid="sheet-tab"]')[0];
      if (!(firstSheet instanceof HTMLButtonElement)) throw new Error('Missing first sheet tab');
      firstSheet.click();
    })()`);
    await setSelection(view, 1, 1, 2, 2);
    await view.evaluate(`(() => {
      const data = Array.from(document.querySelectorAll('[role="menubar"] [role="menuitem"]'))
        .find((entry) => entry.textContent?.trim() === 'Data');
      if (!(data instanceof HTMLButtonElement)) throw new Error('Missing Data menu');
      data.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-command-id="named-range-manager"]'))`,
      "true",
    );
    await view.click('[data-command-id="named-range-manager"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="named-range-manager-layer"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="named-range-reference"]')?.value ?? ''`,
      "='Sheet1'!$B$2:$C$3",
    );
    await clickByTestId(view, "named-range-reference-pick");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="named-range-reference"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await view.evaluate(`(() => {
      const secondSheet = document.querySelectorAll('[data-testid="sheet-tab"]')[1];
      if (!(secondSheet instanceof HTMLButtonElement)) throw new Error('Missing second sheet tab');
      secondSheet.click();
    })()`);
    await setSelection(view, 3, 3, 4, 4);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="named-range-reference"]')?.value ?? ''`,
      "='Sheet2'!$D$4:$E$5",
    );
    await view.evaluate(`document.body.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }))`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="named-range-reference"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await clickByTestId(view, "named-range-reference-done");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const state = runtime.getSpreadsheetRuntime().session.getState();
        return JSON.stringify({
          activeCell: state.selection.activeCell,
          picking: document.querySelector('[data-testid="named-range-reference"]')
            ?.getAttribute('data-picking') ?? '',
          reference: document.querySelector('[data-testid="named-range-reference"]')?.value ?? '',
        });
      })()`,
      JSON.stringify({
        activeCell: { row: 1, col: 1 },
        picking: "false",
        reference: "='Sheet2'!$D$4:$E$5",
      }),
    );

    const sheetId = String(await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      return runtime.getSpreadsheetRuntime().session.getState().activeSheetId;
    })()`));
    await setTextInputByTestId(view, "named-range-name", "BrowserBlock");
    await setSelectValueByTestId(view, "named-range-scope", `worksheet:${sheetId}`);
    await clickByTestId(view, "named-range-save");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const item = runtime.getSpreadsheetRuntime().session.namedRanges
          .getReadModel().items.find((entry) => entry.name === 'BrowserBlock');
        return JSON.stringify(item ? {
          reference: item.reference,
          scope: item.scope,
        } : null);
      })()`,
      JSON.stringify({
        reference: "='Sheet2'!$D$4:$E$5",
        scope: { kind: "worksheet", sheetId },
      }),
    );

    await setTextInputByTestId(view, "named-range-reference", "='Sheet1'!$F$6:$G$7");
    await clickByTestId(view, "named-range-save");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return runtime.getSpreadsheetRuntime().session.namedRanges
          .getReadModel().items[0]?.reference ?? '';
      })()`,
      "='Sheet1'!$F$6:$G$7",
    );
    await clickByTestId(view, "named-range-navigate");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const state = runtime.getSpreadsheetRuntime().session.getState();
        return JSON.stringify({
          activeCell: state.selection.activeCell,
          dialogOpen: !!document.querySelector('[data-testid="named-range-manager-layer"]'),
          range: state.selection.ranges[0],
        });
      })()`,
      JSON.stringify({
        activeCell: { row: 5, col: 5 },
        dialogOpen: false,
        range: { start: { row: 5, col: 5 }, end: { row: 6, col: 6 } },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-named-range-manager-failure");
    throw new Error(
      `Bun WebView named-range manager test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("downloads and safely reopens the XLSX workbook-semantics baseline", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "Label");
    await setCellInputFromStore(view, 0, 1, "Value");
    await setCellInputFromStore(view, 1, 0, "Browser XLSX");
    await setCellInputFromStore(view, 1, 1, "=1+2");
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sheetId = engine.getState().sheetOrder[0];
      engine.setSheetTabColor(sheetId, '#7c3aed');
      engine.defineNamedRange('BrowserData', {
        sheetId,
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      });
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 1, col: 1 },
      }, { name: 'BrowserTable' });
      if (!table) throw new Error('Expected BrowserTable creation');
      const filterTarget = { kind: 'table', sheetId, tableId: table.id };
      engine.setFilterTargetColumnCriterion(
        filterTarget,
        0,
        { type: 'equals', value: 'Browser XLSX' },
      );
      engine.sortFilterTargetByColumn(filterTarget, 1, 'desc');
      engine.groupRows(sheetId, 2, 2);
      engine.groupColumns(sheetId, 2, 2);
      const rowGroup = engine.getOutlineGroups(sheetId, 'row')[0];
      if (!rowGroup) throw new Error('Expected row outline group');
      engine.setOutlineGroupCollapsed(sheetId, 'row', rowGroup.id, true);
      engine.addConditionalFormatRule(sheetId, {
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }],
        condition: { type: 'cellValue', operator: 'greaterThan', value: 2 },
        format: { bgColor: '#dcfce7' },
      });
      engine.addConditionalFormatRule(sheetId, {
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        condition: { type: 'text', operator: 'equalTo', value: 'Browser XLSX' },
        format: { bold: true },
      });
      engine.addConditionalFormatRule(sheetId, {
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }],
        condition: {
          type: 'dataBar',
          color: '#2563eb',
          negativeColor: '#dc2626',
          axisColor: '#111827',
          showValue: false,
        },
        format: {},
      });
      engine.setWorksheetPrintSettings(sheetId, {
        orientation: 'landscape',
        scaling: { kind: 'fit-width' },
        printGridlines: true,
        printArea: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
      });
      engine.formatCells(sheetId, [{ row: 1, col: 0 }], { wrapStyle: 'clip' });
    })()`);
    await view.evaluate(`(() => {
      globalThis.__xlsxDownloads = [];
      URL.createObjectURL = (blob) => {
        const index = globalThis.__xlsxDownloads.length;
        globalThis.__xlsxDownloads.push({ blob, download: '', href: 'blob:xlsx-' + index });
        return 'blob:xlsx-' + index;
      };
      URL.revokeObjectURL = () => {};
      HTMLAnchorElement.prototype.click = function () {
        const entry = globalThis.__xlsxDownloads.at(-1);
        if (entry) {
          entry.download = this.download;
          entry.href = this.href;
        }
      };
      document.querySelector('[role="menuitem"][aria-controls="app-menu-file"]')?.click();
    })()`);
    await view.click('[data-testid="app-menu-submenu-file-download"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-menu-category="file"] [data-command-id="file-download-xlsx"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-menu-category="file"] [data-command-id="file-download-xlsx"]');
    await waitForExpression(
      view,
      `String(globalThis.__xlsxDownloads?.length ?? 0)`,
      "1",
      10_000,
    );
    await waitForExpression(
      view,
      `(async () => {
        const entry = globalThis.__xlsxDownloads?.[0];
        if (!entry) return '';
        const bytes = new Uint8Array(await entry.blob.arrayBuffer());
        return JSON.stringify({
          download: entry.download,
          mimeType: entry.blob.type,
          zip: String.fromCharCode(bytes[0] ?? 0, bytes[1] ?? 0),
        });
      })()`,
      JSON.stringify({
        download: "Untitled spreadsheet.xlsx",
        mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        zip: "PK",
      }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="xlsx-warning-details"] summary')?.textContent?.trim() ?? ''`,
      "Compatibility details (1)",
    );
    await view.click('[data-testid="xlsx-warning-details"] summary');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="xlsx-warning-details"] li')?.textContent?.trim() ?? ''`,
      "Sheet1: Clip text behavior is exported as ordinary unwrapped text.",
    );
    await captureFailure(view, "webview-xlsx-warning-details");

    await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'n', ctrlKey: true, bubbles: true, cancelable: true,
    }))`);
    await view.evaluate(`(async () => {
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      const entry = globalThis.__xlsxDownloads?.[0];
      if (!(input instanceof HTMLInputElement) || !entry) throw new Error('Missing XLSX input');
      const file = new File([entry.blob], 'Browser roundtrip.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        const state = engine.getState();
        const dataBar = state.sheets[sheetId]?.conditionalFormats
          ?.find((rule) => rule.condition.type === 'dataBar')?.condition ?? null;
        return JSON.stringify({
          conditionalFormats: state.sheets[sheetId]?.conditionalFormats?.length ?? 0,
          dataBar,
          formula: engine.getCellData(sheetId, 1, 1)?.input ?? null,
          input: engine.getCellData(sheetId, 1, 0)?.input ?? null,
          name: document.querySelector('[data-testid="workbook-name"]')?.textContent ?? '',
          namedRange: state.namedRanges?.BROWSERDATA?.name ?? null,
          orientation: state.sheets[sheetId]?.printSettings?.orientation ?? null,
          rowGroup: state.sheets[sheetId]?.rowGroups?.[0]
              ? {
                start: state.sheets[sheetId].rowGroups[0].start,
                end: state.sheets[sheetId].rowGroups[0].end,
                collapsed: state.sheets[sheetId].rowGroups[0].collapsed,
              }
            : null,
          tabColor: state.sheets[sheetId]?.tabColor ?? null,
          table: Object.values(state.tables ?? {})[0]?.name ?? null,
          tableFilter: Object.values(state.tables ?? {})[0]?.filter ?? null,
        });
      })()`,
      JSON.stringify({
        conditionalFormats: 3,
        dataBar: {
          type: "dataBar",
          color: "#2563eb",
          negativeColor: "#dc2626",
          axisColor: "#111827",
          showValue: false,
        },
        formula: "=1+2",
        input: "Browser XLSX",
        name: "Browser roundtrip",
        namedRange: "BrowserData",
        orientation: "landscape",
        rowGroup: { start: 2, end: 3, collapsed: true },
        tabColor: "#7c3aed",
        table: "BrowserTable",
        tableFilter: {
          criteria: { 0: { type: "equals", value: "Browser XLSX" } },
          sort: { kind: "value", col: 1, order: "desc" },
        },
      }),
      10_000,
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      globalThis.__runtimeBeforeBrokenXlsx = runtime.getSpreadsheetRuntime().id;
      const input = document.querySelector('[data-testid="native-workbook-file-input"]');
      if (!(input instanceof HTMLInputElement)) throw new Error('Missing XLSX input');
      const file = new File(['broken'], 'broken.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      Object.defineProperty(input, 'files', { configurable: true, value: [file] });
      input.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = engine.getState().sheetOrder[0];
        return JSON.stringify({
          input: engine.getCellData(sheetId, 1, 0)?.input ?? null,
          runtimeUnchanged: runtime.getSpreadsheetRuntime().id === globalThis.__runtimeBeforeBrokenXlsx,
          hasError: !!document.querySelector('[role="alert"]'),
        });
      })()`,
      JSON.stringify({
        input: "Browser XLSX",
        runtimeUnchanged: true,
        hasError: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-xlsx-workbook-failure");
    throw new Error(
      `XLSX workbook WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("dispatches the shared command registry from application menus and finder", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="app-menu-bar"] > div > [role="menuitem"]').length)`,
      "6",
    );

    await view.click('[role="menuitem"][aria-controls="app-menu-insert"]');
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-menu-category="insert"]');
        const command = menu?.querySelector('[data-command-id="create-table"]');
        const rect = menu?.getBoundingClientRect();
        return String(
          command instanceof HTMLButtonElement
          && rect
          && rect.left >= 0
          && rect.right <= innerWidth
          && rect.top >= 0
          && rect.bottom <= innerHeight
        );
      })()`,
      "true",
    );
    await view.click('[data-menu-category="insert"] [data-command-id="create-table"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Create Table",
    );
    await pressKey(view, "Escape");

    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("create table");
    await waitForExpression(
      view,
      `document.querySelector('[role="option"][data-command-id="create-table"]')?.textContent?.includes('Create Table') ?? false`,
      "true",
    );
    await view.click('[role="option"][data-command-id="create-table"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Create Table",
    );
    await pressKey(view, "Escape");

    await view.click('[role="menuitem"][aria-controls="app-menu-insert"]');
    await view.click('[data-testid="app-menu-submenu-insert-rows"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-menu-category="insert"] [data-command-id="insert-rows-above"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await pressKey(view, "Escape");

    await rightClickCell(view, 0, 0);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="grid-context-menu"] [data-command-id="insert-rows-above"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await pressKey(view, "Escape");

    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("insert rows above");
    await waitForExpression(
      view,
      `String(document.querySelector('[role="option"][data-command-id="insert-rows-above"]') instanceof HTMLButtonElement)`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-application-menu-failure");
    throw new Error(
      `Application menu WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("toggles and persists worksheet gridline visibility in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  const hasBodyGridlinePixels = `(() => {
    const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
    if (!(canvas instanceof HTMLCanvasElement)) return 'missing';
    const ctx = canvas.getContext('2d');
    const rect = canvas.getBoundingClientRect();
    if (!ctx || rect.width <= 0 || rect.height <= 0) return 'missing';
    const scaleX = canvas.width / rect.width;
    const scaleY = canvas.height / rect.height;
    const left = Math.ceil((${ROW_HEADER_WIDTH} + 2) * scaleX);
    const top = Math.ceil((${COL_HEADER_HEIGHT} + 2) * scaleY);
    const width = Math.max(1, canvas.width - left - Math.ceil(20 * scaleX));
    const height = Math.max(1, canvas.height - top - Math.ceil(20 * scaleY));
    const data = ctx.getImageData(left, top, width, height).data;
    let count = 0;
    for (let index = 0; index < data.length; index += 4) {
      if (data[index] === 229 && data[index + 1] === 231 && data[index + 2] === 235) {
        count += 1;
      }
    }
    return String(count > 100);
  })()`;

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await waitForExpression(view, hasBodyGridlinePixels, "true");

    await view.click('[role="menuitem"][aria-controls="app-menu-view"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menu"][aria-label="View"]'))`,
      "true",
    );
    await view.click('[data-testid="app-menu-submenu-view-show"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-menu-category="view"] [data-command-id="view-gridlines"]')?.getAttribute('aria-checked') ?? ''`,
      "true",
    );
    await view.click('[data-menu-category="view"] [data-command-id="view-gridlines"]');

    await waitForExpression(view, hasBodyGridlinePixels, "false");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return 'false';
        const data = JSON.parse(raw);
        return String(data.sheets?.[data.sheetOrder?.[0]]?.showGridlines === false);
      })()`,
      "true",
    );

    await view.click('[role="menuitem"][aria-controls="app-menu-view"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menu"][aria-label="View"]'))`,
      "true",
    );
    await view.click('[data-testid="app-menu-submenu-view-show"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-menu-category="view"] [data-command-id="view-gridlines"]')?.getAttribute('aria-checked') ?? ''`,
      "false",
    );
    await pressKey(view, "Escape");
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!document.querySelector('[role="menu"][aria-label="View"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const button = document.querySelector('[data-testid="toolbar-main"] [data-command-id="view-gridlines"]');
      if (!(button instanceof HTMLButtonElement)) throw new Error('Missing toolbar gridlines command');
      button.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    })()`);

    await view.click('[data-testid="toolbar-main"] [data-command-id="view-gridlines"]');
    await waitForExpression(view, hasBodyGridlinePixels, "true");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return 'false';
        const data = JSON.parse(raw);
        return String(data.sheets?.[data.sheetOrder?.[0]]?.showGridlines === true);
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-gridline-visibility-failure");
    throw new Error(
      `Worksheet gridline visibility WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("applies and uses a literal-list data validation rule in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 0, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-menu-category="data"] [data-command-id="data-validation"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );

    await view.evaluate(`(() => {
      const textarea = document.querySelector('[data-testid="data-validation-values-input"]');
      if (!(textarea instanceof HTMLTextAreaElement)) {
        throw new Error('Missing validation values input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value');
      descriptor?.set?.call(textarea, 'North\\nSouth');
      textarea.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await setSelectValueByTestId(view, "data-validation-invalid-behavior", "warn");
    await setTextInputByTestId(view, "data-validation-input-message", "Choose North or South");
    await setTextInputByTestId(view, "data-validation-error-message", "Pick a region");
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `String(!document.querySelector('[role="dialog"][aria-label="Data validation"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        return JSON.stringify({
          error: rule?.errorMessage?.message ?? '',
          values: rule?.condition.kind === 'list' ? rule.condition.values : [],
        });
      })()`,
      JSON.stringify({ error: "Pick a region", values: ["North", "South"] }),
    );

    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-dropdown-button"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-input-help"]')?.textContent?.trim() ?? '')`,
      "Choose North or South",
    );

    await view.evaluate(`(async () => {
      const { session } = await import('/src/store/spreadsheet-runtime.ts');
      session.editor.startEditing('West');
      return String(session.editor.commitEdit());
    })()`);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-feedback-message"]')?.textContent?.trim() ?? '')`,
      "Pick a region",
    );

    await view.click('[data-testid="data-validation-dropdown-button"]');
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="data-validation-option-"]').length)`,
      "2",
    );
    await view.click('[data-testid="data-validation-option-1"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "South",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-data-validation-failure");
    throw new Error(
      `Data validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("pastes data validation without replacing cell content in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      const sheetId = session.getState().activeSheetId;
      engine.setCellInput(sheetId, 0, 0, 'Allowed');
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        source: { kind: 'literal', values: ['Allowed'] },
        invalidBehavior: 'reject',
        allowBlank: false,
      });
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.copy();
      engine.setCellInput(sheetId, 2, 2, 'Keep');
      session.selection.setActiveCell({ row: 2, col: 2 });
    })()`);

    await clickButtonByLabel(view, "Paste special");
    await waitForExpression(
      view,
      `String(document.querySelector('[role="menuitem"][aria-label="Validation"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[role="menuitem"][aria-label="Validation"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const sheetId = session.getState().activeSheetId;
        const cell = engine.getCellData(sheetId, 2, 2);
        const rule = engine.getDataValidationRule(sheetId, { row: 2, col: 2 });
        return JSON.stringify({
          input: cell?.input ?? '',
          values: rule?.condition.kind === 'list' ? rule.condition.source.values : [],
        });
      })()`,
      JSON.stringify({ input: "Keep", values: ["Allowed"] }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-data-validation-paste-special-failure");
    throw new Error(
      `Data validation Paste Special WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("transposes, skips blanks, calculates, persists, and restores Paste Special in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const { engine, session } = runtime;
      const sheetId = session.getState().activeSheetId;
      engine.setCellInput(sheetId, 0, 0, '2');
      session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
      session.clipboard.copy();
      engine.setCellInput(sheetId, 3, 3, '10');
      engine.setCellInput(sheetId, 3, 4, 'Keep');
      session.selection.setActiveCell({ row: 3, col: 3 });
    })()`);

    await clickButtonByText(view, "Edit");
    await view.click('[data-command-id="paste-special"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"] h2')?.textContent?.trim() ?? ''`,
      "Paste special",
    );
    await view.click('[data-testid="paste-special-operation-add"]');
    await view.click('[data-testid="paste-special-skip-blanks"]');
    await view.click('[data-testid="paste-special-transpose"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.textContent?.includes('Copy A1:A2 to D4:E4') ?? false`,
      "true",
    );
    await view.click('[data-testid="paste-special-apply"]');

    const resultExpression = `(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const { engine, session } = runtime;
      const sheetId = session.getState().activeSheetId;
      const raw = localStorage.getItem('msheet-data');
      const persisted = raw ? JSON.parse(raw) : null;
      return JSON.stringify({
        first: engine.getCellData(sheetId, 3, 3)?.input ?? '',
        second: engine.getCellData(sheetId, 3, 4)?.input ?? '',
        persistedFirst: persisted?.sheets?.[sheetId]?.cells?.['3,3']?.input ?? '',
        selection: (() => {
          const range = session.getState().selection.ranges[0];
          return range
            ? [range.start.row, range.start.col, range.end.row, range.end.col].join(',')
            : '';
        })(),
      });
    })()`;
    await waitForExpression(
      view,
      resultExpression,
      JSON.stringify({
        first: "12",
        second: "Keep",
        persistedFirst: "12",
        selection: "3,3,3,4",
      }),
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const { engine, session } = runtime;
        const sheetId = session.getState().activeSheetId;
        return JSON.stringify({
          first: engine.getCellData(sheetId, 3, 3)?.input ?? '',
          second: engine.getCellData(sheetId, 3, 4)?.input ?? '',
        });
      })()`,
      JSON.stringify({ first: "10", second: "Keep" }),
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(view, resultExpression, JSON.stringify({
      first: "12",
      second: "Keep",
      persistedFirst: "12",
      selection: "3,3,3,4",
    }));
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-paste-special-failure");
    throw new Error(
      `Paste Special WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("paints formatting once through a pointer and persists it in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const { engine, session } = runtime;
      const sheetId = session.getState().activeSheetId;
      engine.setCellInput(sheetId, 0, 0, 'Source A');
      engine.setCellInput(sheetId, 0, 1, 'Source B');
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.toolbar.formatSelectedCells({ bold: true, displayFormat: '#,##0.00' });
      session.selection.setActiveCell({ row: 0, col: 1 });
      session.toolbar.formatSelectedCells({ bgColor: '#ffee88', italic: true });
      session.toolbar.applyBorderPreset('top');
      session.conditionalFormats.addRule(
        { type: 'formula', formula: '=A1>0' },
        { textColor: '#aa0000' },
      );
      session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
      for (let row = 3; row <= 4; row += 1) {
        for (let col = 3; col <= 6; col += 1) {
          engine.setCellInput(sheetId, row, col, 'Keep ' + row + ',' + col);
        }
      }
      engine.setCellInput(sheetId, 3, 4, '=D4&" kept"');
    })()`);

    await clickButtonByLabel(view, "Format Painter");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        return JSON.stringify({
          active: runtime.session.formatPainter.getReadModel().active,
          cursor: canvas instanceof HTMLCanvasElement ? canvas.style.cursor : '',
          pointerMode: runtime.interaction.getState().pointerMode,
          domMode: canvas?.getAttribute('data-format-painter-active') ?? '',
        });
      })()`,
      JSON.stringify({
        active: true,
        cursor: "copy",
        pointerMode: "formatPainter",
        domMode: "true",
      }),
    );

    await clickCell(view, 3, 3);

    const resultExpression = `(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const { engine, session, interaction } = runtime;
      const sheetId = session.getState().activeSheetId;
      const raw = localStorage.getItem('msheet-data');
      const persisted = raw ? JSON.parse(raw) : null;
      const targetRules = (engine.getSheet(sheetId)?.conditionalFormats ?? [])
        .filter((rule) => rule.ranges.some((range) => range.start.row >= 3));
      return JSON.stringify({
        active: session.formatPainter.getReadModel().active,
        firstFormat: (() => {
          const format = engine.getCellData(sheetId, 3, 3)?.format;
          return [format?.bold ?? null, format?.displayFormat ?? null];
        })(),
        firstInput: engine.getCellData(sheetId, 3, 3)?.input ?? '',
        formulaFormat: (() => {
          const format = engine.getCellData(sheetId, 3, 4)?.format;
          return [format?.bgColor ?? null, format?.italic ?? null];
        })(),
        formulaInput: engine.getCellData(sheetId, 3, 4)?.input ?? '',
        persistedFormat: (() => {
          const format = persisted?.sheets?.[sheetId]?.cells?.['3,3']?.format;
          return [format?.bold ?? null, format?.displayFormat ?? null];
        })(),
        pointerMode: interaction.getState().pointerMode,
        ruleFormulas: targetRules
          .map((rule) => rule.condition.type === 'formula' ? rule.condition.formula : '')
          .filter(Boolean)
          .sort(),
      });
    })()`;
    const paintedResult = JSON.stringify({
      active: false,
      firstFormat: [true, "#,##0.00"],
      firstInput: "Keep 3,3",
      formulaFormat: ["#ffee88", true],
      formulaInput: '=D4&" kept"',
      persistedFormat: [true, "#,##0.00"],
      pointerMode: "idle",
      ruleFormulas: ["=D4>0"],
    });
    await waitForExpression(view, resultExpression, paintedResult);

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const { engine, session } = runtime;
        const sheetId = session.getState().activeSheetId;
        return JSON.stringify({
          format: engine.getCellData(sheetId, 3, 3)?.format ?? null,
          input: engine.getCellData(sheetId, 3, 3)?.input ?? '',
          targetRules: (engine.getSheet(sheetId)?.conditionalFormats ?? [])
            .filter((rule) => rule.ranges.some((range) => range.start.row >= 3)).length,
        });
      })()`,
      JSON.stringify({ format: null, input: "Keep 3,3", targetRules: 0 }),
    );

    await view.evaluate(`(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      runtime.session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    })()`);
    await clickButtonByLabel(view, "Format Painter");
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        return JSON.stringify({
          active: runtime.session.formatPainter.getReadModel().active,
          pointerMode: runtime.interaction.getState().pointerMode,
        });
      })()`,
      JSON.stringify({ active: false, pointerMode: "idle" }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-format-painter-failure");
    throw new Error(
      `Format Painter WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("applies and toggles a checkbox data validation rule in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 0, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "checkbox");
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        return JSON.stringify({
          condition: rule?.condition.kind ?? null,
          presentation: rule?.presentation?.kind ?? null,
        });
      })()`,
      JSON.stringify({ condition: "boolean", presentation: "checkbox" }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="data-validation-checkbox-0-0"]')?.getAttribute('aria-label') ?? ''`,
      "Checkbox: Unchecked (blank value)",
    );

    await view.click('[data-testid="data-validation-checkbox-0-0"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return JSON.stringify({
          input: engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '',
          checked: document.querySelector('[data-testid="data-validation-checkbox-0-0"]')?.getAttribute('aria-checked') ?? '',
        });
      })()`,
      JSON.stringify({ input: "TRUE", checked: "true" }),
    );

    await view.evaluate(`document.querySelector('[data-testid="grid-root"]')?.focus()`);
    await pressKey(view, " ");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return JSON.stringify({
          input: engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '',
          checked: document.querySelector('[data-testid="data-validation-checkbox-0-0"]')?.getAttribute('aria-checked') ?? '',
        });
      })()`,
      JSON.stringify({ input: "FALSE", checked: "false" }),
    );

    await view.evaluate(`(async () => {
      const { undo } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      undo();
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "TRUE",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-checkbox-validation-failure");
    throw new Error(
      `Checkbox data validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("enforces locale-aware numeric validation in editor and formula bar in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setSettings({
        locale: 'fr-FR',
        decimalSeparator: ',',
        thousandsSeparator: ' ',
      });
      commands.setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    })()`);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "decimal");
    await setSelectValueByTestId(view, "data-validation-numeric-operator", "between");
    await setTextInputByTestId(view, "data-validation-numeric-operand", "1,5");
    await setTextInputByTestId(view, "data-validation-numeric-operand-2", "2,5");
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedRule = persisted?.sheets?.[session.getState().activeSheetId]?.dataValidationRules?.[0];
        return JSON.stringify({ condition: rule?.condition ?? null, persisted: persistedRule?.condition ?? null });
      })()`,
      JSON.stringify({
        condition: {
          kind: "number",
          mode: "decimal",
          operator: "between",
          operand: { kind: "literal", value: 1.5 },
          operand2: { kind: "literal", value: 2.5 },
        },
        persisted: {
          kind: "number",
          mode: "decimal",
          operator: "between",
          operand: { kind: "literal", value: 1.5 },
          operand2: { kind: "literal", value: 2.5 },
        },
      }),
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("3,5");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Enter a number that meets the validation rule.",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('textarea[aria-label="Formula bar"]');
      if (!(input instanceof HTMLTextAreaElement)) throw new Error('Missing formula bar');
      const descriptor = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value');
      descriptor?.set?.call(input, '2');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "2",
    );

    await setSelection(view, 1, 0, 1, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("=1+1");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return engine.getCellData(session.getState().activeSheetId, 1, 0)?.input ?? '';
      })()`,
      "=1+1",
    );

    await setSelection(view, 2, 0, 2, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("=1/2");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="cell-editor-validation-error"]') instanceof HTMLElement)`,
      "true",
    );
    await view.evaluate(`(async () => {
      const display = await import('/src/store/display-language-model.ts');
      display.setDisplayLanguage('fr');
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Saisissez un nombre qui respecte la règle de validation.",
    );
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-numeric-validation-failure");
    throw new Error(
      `Numeric data validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("configures and enforces text-length validation with calculated text in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 0, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "textLength");
    await setSelectValueByTestId(view, "data-validation-numeric-operator", "between");
    await setTextInputByTestId(view, "data-validation-numeric-operand", "2");
    await setTextInputByTestId(view, "data-validation-numeric-operand-2", "4");
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedRule = persisted?.sheets?.[session.getState().activeSheetId]?.dataValidationRules?.[0];
        return JSON.stringify({ condition: rule?.condition ?? null, persisted: persistedRule?.condition ?? null });
      })()`,
      JSON.stringify({
        condition: {
          kind: "number",
          mode: "textLength",
          operator: "between",
          operand: { kind: "literal", value: 2 },
          operand2: { kind: "literal", value: 4 },
        },
        persisted: {
          kind: "number",
          mode: "textLength",
          operator: "between",
          operand: { kind: "literal", value: 2 },
          operand2: { kind: "literal", value: 4 },
        },
      }),
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await view.type('="abc"');
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const cell = engine.getCellData(session.getState().activeSheetId, 0, 0);
        return JSON.stringify({ input: cell?.input ?? '', value: cell?.value ?? null });
      })()`,
      JSON.stringify({ input: '="abc"', value: "abc" }),
    );

    await setSelection(view, 0, 0, 0, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type('="a"');
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Enter text with a valid length.",
    );
    await view.evaluate(`(async () => {
      const display = await import('/src/store/display-language-model.ts');
      display.setDisplayLanguage('fr');
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Saisissez un texte dont la longueur respecte la règle de validation.",
    );
    await pressKey(view, "Escape");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-text-length-validation-failure");
    throw new Error(
      `Text-length validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("configures and enforces custom-formula validation in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 2, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "customFormula");
    await view.click('[data-testid="data-validation-custom-formula-pick"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-custom-formula"]')?.getAttribute('data-picking') ?? '')`,
      "true",
    );
    await setSelection(view, 0, 0, 0, 0);
    await view.evaluate(`document.body.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }))`);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-custom-formula"]')?.getAttribute('data-picking') ?? '')`,
      "true",
    );
    await clickByTestId(view, "data-validation-custom-formula-done");
    await waitForExpression(
      view,
      `JSON.stringify({
        formula: document.querySelector('[data-testid="data-validation-custom-formula"]')?.value ?? '',
        picking: document.querySelector('[data-testid="data-validation-custom-formula"]')?.getAttribute('data-picking') ?? '',
        target: document.querySelector('[data-testid="active-cell-label"]')?.value ?? '',
      })`,
      JSON.stringify({ formula: "=A1", picking: "false", target: "A1:A3" }),
    );
    await setTextInputByTestId(view, "data-validation-custom-formula", "=AND(A1>0,A1<10)");
    await view.click('[data-testid="data-validation-allow-blank"]');
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const sheetId = session.getState().activeSheetId;
        const rule = engine.getDataValidationRule(sheetId, { row: 2, col: 0 });
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedRule = persisted?.sheets?.[sheetId]?.dataValidationRules?.[0];
        return JSON.stringify({
          condition: rule?.condition ?? null,
          allowBlank: rule?.allowBlank ?? null,
          persisted: persistedRule?.condition ?? null,
        });
      })()`,
      JSON.stringify({
        condition: {
          kind: "customFormula",
          formula: "=AND(A1>0,A1<10)",
          formulaAnchor: { row: 0, col: 0 },
        },
        allowBlank: false,
        persisted: {
          kind: "customFormula",
          formula: "=AND(A1>0,A1<10)",
          formulaAnchor: { row: 0, col: 0 },
        },
      }),
    );

    await setSelection(view, 0, 0, 0, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("5");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "5",
    );

    await setSelection(view, 1, 0, 1, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("10");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Enter a value that satisfies the custom formula.",
    );
    await view.evaluate(`(async () => {
      const display = await import('/src/store/display-language-model.ts');
      display.setDisplayLanguage('fr');
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Saisissez une valeur qui respecte la formule personnalisée.",
    );
    await pressKey(view, "Escape");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const sheetId = session.getState().activeSheetId;
        session.selection.setActiveCell({ row: 2, col: 0 });
        const paste = session.clipboard.pasteText('-1');
        session.selection.setActiveCell({ row: 0, col: 0 });
        const clear = session.toolbar.clearSelection();
        return JSON.stringify({
          pasteOk: paste.ok,
          pasteCode: paste.ok ? '' : paste.error.code,
          clearOk: clear.ok,
          clearCode: clear.ok ? '' : clear.error.code,
          retained: engine.getCellData(sheetId, 0, 0)?.input ?? '',
        });
      })()`,
      JSON.stringify({
        pasteOk: false,
        pasteCode: "dataValidation",
        clearOk: false,
        clearCode: "dataValidation",
        retained: "5",
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-custom-formula-validation-failure");
    throw new Error(
      `Custom-formula validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("picks a data-validation source range from the grid in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 0, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "range");
    await view.click('[data-testid="data-validation-source-range-pick"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-source-range"]')?.getAttribute('data-picking') ?? '')`,
      "true",
    );

    await setSelection(view, 0, 4, 1, 4);
    await view.evaluate(`document.body.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }))`);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-source-range"]')?.getAttribute('data-picking') ?? '')`,
      "true",
    );
    await clickByTestId(view, "data-validation-source-range-done");
    await waitForExpression(
      view,
      `JSON.stringify({
        range: document.querySelector('[data-testid="data-validation-source-range"]')?.value ?? '',
        picking: document.querySelector('[data-testid="data-validation-source-range"]')?.getAttribute('data-picking') ?? '',
        target: document.querySelector('[data-testid="active-cell-label"]')?.value ?? '',
      })`,
      JSON.stringify({ range: "E1:E2", picking: "false", target: "A1" }),
    );

    await clickButtonByText(view, "Apply");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        return JSON.stringify({
          source: rule?.condition.kind === 'list' && rule.condition.source.kind === 'range'
            ? {
                kind: rule.condition.source.kind,
                sheetId: rule.condition.source.sheetId,
                start: {
                  row: rule.condition.source.range.start.row,
                  col: rule.condition.source.range.start.col,
                },
                end: {
                  row: rule.condition.source.range.end.row,
                  col: rule.condition.source.range.end.col,
                },
              }
            : null,
          target: session.getState().selection.activeCell,
        });
      })()`,
      JSON.stringify({
        source: {
          kind: "range",
          sheetId: "sheet_1",
          start: { row: 0, col: 4 },
          end: { row: 1, col: 4 },
        },
        target: { row: 0, col: 0 },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-data-validation-range-picker-failure");
    throw new Error(
      `Data validation range-picker WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps range and named-range validation dropdowns live in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 4, "Open");
    await setCellInputFromStore(view, 1, 4, "Closed");
    await view.evaluate(`(async () => {
      const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
      const sheetId = session.getState().activeSheetId;
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        source: {
          kind: 'range',
          sheetId,
          range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
        },
      });
    })()`);
    await setSelection(view, 0, 0, 0, 0);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-dropdown-button"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-testid="data-validation-dropdown-button"]');
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid^="data-validation-option-"]')).map((entry) => entry.textContent?.trim()).join('|'))`,
      "Open|Closed",
    );
    await view.evaluate(`document.body.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))`);
    await setCellInputFromStore(view, 0, 4, "In progress");
    await view.click('[data-testid="data-validation-dropdown-button"]');
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid^="data-validation-option-"]')).map((entry) => entry.textContent?.trim()).join('|'))`,
      "In progress|Closed",
    );
    await view.evaluate(`document.body.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))`);

    await view.evaluate(`(async () => {
      const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
      const sheetId = session.getState().activeSheetId;
      engine.defineNamedRange('BrowserStatuses', {
        sheetId,
        start: { row: 0, col: 4 },
        end: { row: 1, col: 4 },
      });
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        source: { kind: 'namedRange', name: 'BrowserStatuses' },
      });
    })()`);
    await setSelection(view, 1, 0, 1, 0);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="active-cell-label"]')?.value ?? ''`,
      "A2",
    );
    await view.click('[data-testid="data-validation-dropdown-button"]');
    const namedDiagnostic = await view.evaluate(`(async () => {
      const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
      const sheetId = session.getState().activeSheetId;
      const rule = engine.getDataValidationRule(sheetId, { row: 1, col: 0 });
      const dropdown = session.dataValidation.getDropdownReadModel(sheetId, { row: 1, col: 0 });
      return JSON.stringify({
        active: session.getState().selection.activeCell,
        rule: rule?.condition.source ?? null,
        namedRange: engine.getNamedRange('BrowserStatuses') ?? null,
        dropdown: dropdown ? { options: dropdown.options.map((option) => option.value), sourceError: dropdown.sourceError ?? null } : null,
      });
    })()`);
    if (!namedDiagnostic.includes('"options":["In progress","Closed"]')) {
      throw new Error(`Named source diagnostic: ${namedDiagnostic}`);
    }
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid^="data-validation-option-"]')).map((entry) => entry.textContent?.trim()).join('|'))`,
      "In progress|Closed",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-data-validation-source-failure");
    throw new Error(
      `Data validation source WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps a configurable status summary visible on a narrow viewport", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 480,
    height: 720,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 1, 0, "20");
    await setSelection(view, 0, 0, 1, 0);

    await waitForExpression(
      view,
      `document.querySelector('[data-testid="status-primary-summary"]')?.textContent?.trim() ?? ''`,
      "Sum: 30",
    );
    await waitForExpression(
      view,
      `(() => {
        const primary = document.querySelector('[data-testid="status-primary-summary"]');
        const secondary = document.querySelector('[data-status-summary="countNonBlank"]');
        return String(
          primary instanceof HTMLElement
          && primary.getBoundingClientRect().width > 0
          && secondary instanceof HTMLElement
          && secondary.getBoundingClientRect().width === 0
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="status-primary-summary"]');
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="status-calculation-picker"] [role="menuitemradio"]').length)`,
      "6",
    );
    await view.click('[role="menuitemradio"][aria-label="Maximum: 20"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="status-primary-summary"]')?.textContent?.trim() ?? ''`,
      "Maximum: 20",
    );
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-status-bar-preferences') ?? '{}').primarySummary ?? ''`,
      "maximum",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-status-summary-failure");
    throw new Error(
      `Status summary WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("polishes workbook chrome, inspectors, chart hierarchy, and feedback", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="workbook-save-state"]')?.textContent?.includes('Saved locally') ?? false`,
      "true",
    );

    await view.click('[data-testid="workbook-name"]');
    await setTextInputByTestId(view, "workbook-name-input", "Q3 Planning");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="workbook-name"]')?.textContent?.trim() ?? ''`,
      "Q3 Planning",
    );

    await clickButtonByLabel(view, "Conditional formatting");
    await clickButtonByLabel(view, "Collapse inspector");
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Expand inspector"]'))`,
      "true",
    );
    await clickButtonByLabel(view, "Expand inspector");
    await clickButtonByLabel(view, "Close inspector");

    await setCellInputFromStore(view, 0, 0, "Month");
    await setCellInputFromStore(view, 0, 1, "Revenue");
    await setCellInputFromStore(view, 1, 0, "Jan");
    await setCellInputFromStore(view, 1, 1, "10");
    await setSelection(view, 0, 0, 1, 1);
    await clickButtonByLabel(view, "Insert chart");
    await waitForExpression(
      view,
      `document.querySelector('[data-inspector-tab="setup"]')?.getAttribute('aria-selected') ?? ''`,
      "true",
    );
    await view.click('[data-inspector-tab="customize"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-inspector-tab="customize"]')?.getAttribute('aria-selected') ?? ''`,
      "true",
    );
    await waitForExpression(
      view,
      `String((document.querySelector('[data-testid="chart-editor-title-toggle"]')?.getBoundingClientRect().height ?? 0) > 0)`,
      "true",
    );

    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="toast-viewport"]')?.textContent?.includes('Worksheet added') ?? false`,
      "true",
    );
    for (let index = 0; index < 24; index += 1) {
      await view.click('[data-testid="add-sheet-button"]');
    }
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('button[aria-label="Scroll sheet tabs left"]');
        return String(button instanceof HTMLButtonElement && !button.disabled);
      })()`,
      "true",
    );
    await clickButtonByLabel(view, "Scroll sheet tabs left");
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('button[aria-label="Scroll sheet tabs right"]');
        return String(button instanceof HTMLButtonElement && !button.disabled);
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-shell-polish-failure");
    throw new Error(
      `Shell polish WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("reorders sheet tabs by command and pointer drag in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.click('[data-testid="add-sheet-button"]');
    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet2|Sheet3",
    );

    await view.evaluate(`(() => {
      const tabs = Array.from(document.querySelectorAll('[data-testid="sheet-tab"]'));
      const target = tabs[1];
      if (!(target instanceof HTMLButtonElement)) throw new Error('Missing second sheet tab');
      const rect = target.getBoundingClientRect();
      target.dispatchEvent(new MouseEvent('contextmenu', {
        bubbles: true,
        cancelable: true,
        clientX: rect.left + rect.width / 2,
        clientY: rect.top + rect.height / 2,
      }));
    })()`);
    await clickButtonByText(view, "Move sheet left");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet2|Sheet1|Sheet3",
    );

    await view.evaluate(`(() => {
      const tabs = Array.from(document.querySelectorAll('[data-testid="sheet-tab"]'));
      const source = tabs.find((tab) => tab.textContent?.trim() === 'Sheet1');
      const first = tabs[0];
      if (!(source instanceof HTMLButtonElement) || !(first instanceof HTMLButtonElement)) {
        throw new Error('Missing sheet drag source or target');
      }
      const sourceRect = source.getBoundingClientRect();
      const firstRect = first.getBoundingClientRect();
      const pointerId = 91;
      source.dispatchEvent(new PointerEvent('pointerdown', {
        bubbles: true,
        cancelable: true,
        clientX: sourceRect.left + sourceRect.width / 2,
        clientY: sourceRect.top + sourceRect.height / 2,
        button: 0,
        buttons: 1,
        isPrimary: true,
        pointerId,
        pointerType: 'mouse',
      }));
      window.dispatchEvent(new PointerEvent('pointermove', {
        bubbles: true,
        cancelable: true,
        clientX: firstRect.left - 8,
        clientY: firstRect.top + firstRect.height / 2,
        button: 0,
        buttons: 1,
        isPrimary: true,
        pointerId,
        pointerType: 'mouse',
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="sheet-tab-drop-indicator"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const tabs = Array.from(document.querySelectorAll('[data-testid="sheet-tab"]'));
      const first = tabs[0];
      if (!(first instanceof HTMLButtonElement)) throw new Error('Missing first sheet tab');
      const firstRect = first.getBoundingClientRect();
      window.dispatchEvent(new PointerEvent('pointerup', {
        bubbles: true,
        cancelable: true,
        clientX: firstRect.left - 8,
        clientY: firstRect.top + firstRect.height / 2,
        button: 0,
        buttons: 0,
        isPrimary: true,
        pointerId: 91,
        pointerType: 'mouse',
      }));
    })()`);
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet2|Sheet3",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="sheet-tab"][aria-selected="true"]')?.textContent?.trim() ?? ''`,
      "Sheet3",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="toast-viewport"]')?.textContent?.includes('Moved Sheet1') ?? false`,
      "true",
    );

    await view.evaluate(`(async () => {
      const { session } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      session.undo();
    })()`);
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet2|Sheet1|Sheet3",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-sheet-reorder-failure");
    throw new Error(
      `Sheet reorder WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("duplicates and moves or copies sheets in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "copy me");
    await view.click('[data-testid="add-sheet-button"]');

    const openSheetMenu = async (name: string) => {
      await view.evaluate(`(() => {
        const name = ${JSON.stringify(name)};
        const target = Array.from(
          document.querySelectorAll('[data-testid="sheet-tab"]'),
        ).find((tab) => tab.textContent?.trim() === name);
        if (!(target instanceof HTMLButtonElement)) {
          throw new Error('Missing sheet tab ' + name);
        }
        const rect = target.getBoundingClientRect();
        target.dispatchEvent(new MouseEvent('contextmenu', {
          bubbles: true,
          cancelable: true,
          clientX: rect.left + rect.width / 2,
          clientY: rect.top + rect.height / 2,
        }));
      })()`);
    };

    await openSheetMenu("Sheet1");
    await clickButtonByText(view, "Duplicate sheet");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet1 (2)|Sheet2",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "copy me",
    );

    await openSheetMenu("Sheet1");
    await clickButtonByText(view, "Move or copy…");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="move-copy-sheet-dialog"]'))`,
      "true",
    );
    await setSelectValueByTestId(view, "move-copy-sheet-position", "3");
    await clickButtonByText(view, "Move");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1 (2)|Sheet2|Sheet1",
    );

    await openSheetMenu("Sheet1");
    await clickButtonByText(view, "Move or copy…");
    await setSelectValueByTestId(view, "move-copy-sheet-position", "0");
    await clickCheckboxByTestId(view, "move-copy-sheet-copy");
    await clickButtonByText(view, "Copy");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1 (3)|Sheet1 (2)|Sheet2|Sheet1",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="sheet-tab"][aria-selected="true"]')?.textContent?.trim() ?? ''`,
      "Sheet1 (3)",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-sheet-copy-failure");
    throw new Error(
      `Sheet copy WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("hides and recovers worksheets in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet2",
    );

    const openSheetMenuWithKeyboard = async (name: string) => {
      await view.evaluate(`(() => {
        const name = ${JSON.stringify(name)};
        const target = Array.from(
          document.querySelectorAll('[data-testid="sheet-tab"]'),
        ).find((tab) => tab.textContent?.trim() === name);
        if (!(target instanceof HTMLButtonElement)) {
          throw new Error('Missing sheet tab ' + name);
        }
        target.focus();
        target.dispatchEvent(new KeyboardEvent('keydown', {
          bubbles: true,
          cancelable: true,
          code: 'F10',
          key: 'F10',
          shiftKey: true,
        }));
      })()`);
      await waitForExpression(
        view,
        `document.activeElement?.textContent?.trim() ?? ''`,
        "Move or copy…",
      );
    };

    await openSheetMenuWithKeyboard("Sheet2");
    await pressKey(view, "End");
    await pressKey(view, "ArrowUp");
    await waitForExpression(
      view,
      `document.activeElement?.textContent?.trim() ?? ''`,
      "Hide sheet",
    );
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="sheet-tab"][aria-selected="true"]')?.textContent?.trim() ?? ''`,
      "Sheet1",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const hiddenSheetId = engine.getState().sheetOrder[1];
        return engine.createPersistedState().sheets[hiddenSheetId]?.visibility ?? '';
      })()`,
      "hidden",
    );

    await openSheetMenuWithKeyboard("Sheet1");
    await waitForExpression(
      view,
      `(() => {
        const hide = document.querySelector('[data-testid="hide-sheet-menu-item"]');
        const unhide = document.querySelector('[data-testid="unhide-sheet-menu-item"]');
        return String(hide instanceof HTMLButtonElement && hide.disabled
          && unhide instanceof HTMLButtonElement && !unhide.disabled);
      })()`,
      "true",
    );
    await pressKey(view, "End");
    await waitForExpression(
      view,
      `document.activeElement?.textContent?.trim() ?? ''`,
      "Unhide sheet…",
    );
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(document.activeElement?.getAttribute('data-testid') === 'unhide-sheet-select')`,
      "true",
    );
    await view.evaluate(`document.querySelector('[data-testid="unhide-sheet-submit"]')?.focus()`);
    await pressKey(view, "Tab");
    await waitForExpression(
      view,
      `String(document.activeElement?.getAttribute('data-testid') === 'unhide-sheet-select')`,
      "true",
    );
    await clickButtonByText(view, "Unhide");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet2",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="toast-viewport"]')?.textContent?.includes('Unhidden Sheet2') ?? false`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-sheet-visibility-failure");
    throw new Error(
      `Sheet visibility WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("groups and collapses worksheet rows in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const { session, engine } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      session.selection.setRange(
        { row: 1, col: 0 },
        { row: 3, col: engine.getState().config.cols - 1 },
      );
    })()`);
    await rightClickRowHeader(view, 2);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu-group-rows"]'))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-group-rows"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        const group = engine.getOutlineGroups(sheetId, 'row')[0];
        const control = group
          ? document.querySelector('[data-testid="outline-control-row-' + group.id + '"]')
          : null;
        return JSON.stringify({
          bounds: group ? [group.start, group.end] : null,
          collapsed: group?.collapsed ?? null,
          control: control?.getAttribute('aria-label') ?? null,
        });
      })()`,
      JSON.stringify({
        bounds: [1, 3],
        collapsed: false,
        control: "Collapse rows 2–4",
      }),
    );
    await view.click('[data-testid^="outline-control-row-"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        const group = engine.getOutlineGroups(sheetId, 'row')[0];
        const control = group
          ? document.querySelector('[data-testid="outline-control-row-' + group.id + '"]')
          : null;
        return JSON.stringify({
          collapsed: group?.collapsed ?? null,
          control: control?.getAttribute('aria-label') ?? null,
          hidden: [1, 2, 3].every((row) => engine.isRowHidden(sheetId, row)),
          selection: session.getState().selection.ranges[0],
        });
      })()`,
      JSON.stringify({
        collapsed: true,
        control: "Expand rows 2–4",
        hidden: true,
        selection: {
          start: { row: 4, col: 0 },
          end: { row: 4, col: 25 },
        },
      }),
    );
    await view.evaluate(`(async () => {
      const { session, engine } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      const rows = engine.getState().config.rows;
      session.selection.setRange({ row: 0, col: 1 }, { row: rows - 1, col: 4 });
      if (!session.structural.dispatch({ kind: 'groupColumns' })) {
        throw new Error('Expected outer column group');
      }
      session.selection.setRange({ row: 0, col: 2 }, { row: rows - 1, col: 3 });
      if (!session.structural.dispatch({ kind: 'groupColumns' })) {
        throw new Error('Expected nested column group');
      }
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const controls = Array.from(
          document.querySelectorAll('[data-testid^="outline-control-column-"]'),
        );
        const levels = Array.from(
          document.querySelectorAll('[data-testid^="outline-level-column-"]'),
        );
        const tops = controls.map((control) => Math.round(control.getBoundingClientRect().top));
        return JSON.stringify({
          brackets: document.querySelectorAll(
            '[data-testid^="outline-bracket-column-"]',
          ).length,
          labels: controls.map((control) => control.getAttribute('aria-label')),
          levels: levels.map((control) => control.textContent?.trim()),
          selectedLevel: levels.find(
            (control) => control.getAttribute('aria-pressed') === 'true',
          )?.textContent?.trim() ?? null,
          separateTracks: tops.length === 2 && Math.abs(tops[0] - tops[1]) >= 18,
        });
      })()`,
      JSON.stringify({
        brackets: 2,
        labels: ["Collapse columns 2–5", "Collapse columns 3–4"],
        levels: ["1", "2", "3"],
        selectedLevel: "3",
        separateTracks: true,
      }),
    );
    await captureFailure(view, "webview-excel-outline");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-outline-group-failure");
    throw new Error(
      `Worksheet outline WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("keeps collapsed frozen-prefix outline controls accessible in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const { session, engine } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      const { rows, cols } = engine.getState().config;
      if (!session.toolbar.setFreezePanes(3, 2)) {
        throw new Error('Expected frozen panes to change');
      }
      session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: cols - 1 });
      if (!session.structural.dispatch({ kind: 'groupRows' })) {
        throw new Error('Expected frozen row group');
      }
      session.selection.setRange({ row: 0, col: 0 }, { row: rows - 1, col: 1 });
      if (!session.structural.dispatch({ kind: 'groupColumns' })) {
        throw new Error('Expected frozen column group');
      }
      const sheetId = engine.getState().sheetOrder[0];
      const rowGroup = engine.getOutlineGroups(sheetId, 'row')[0];
      const columnGroup = engine.getOutlineGroups(sheetId, 'column')[0];
      if (!rowGroup || !columnGroup
        || !session.structural.dispatch({
          kind: 'setOutlineGroupCollapsed',
          axis: 'row',
          groupId: rowGroup.id,
          collapsed: true,
        })
        || !session.structural.dispatch({
          kind: 'setOutlineGroupCollapsed',
          axis: 'column',
          groupId: columnGroup.id,
          collapsed: true,
        })) {
        throw new Error('Expected frozen outline groups to collapse');
      }
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        const rowGroup = engine.getOutlineGroups(sheetId, 'row')[0];
        const columnGroup = engine.getOutlineGroups(sheetId, 'column')[0];
        const rowControl = rowGroup
          ? document.querySelector('[data-testid="outline-control-row-' + rowGroup.id + '"]')
          : null;
        const columnControl = columnGroup
          ? document.querySelector('[data-testid="outline-control-column-' + columnGroup.id + '"]')
          : null;
        return JSON.stringify({
          columnCollapsed: columnGroup?.collapsed ?? null,
          columnControl: columnControl?.getAttribute('aria-label') ?? null,
          rowCollapsed: rowGroup?.collapsed ?? null,
          rowControl: rowControl?.getAttribute('aria-label') ?? null,
        });
      })()`,
      JSON.stringify({
        columnCollapsed: true,
        columnControl: "Expand columns 1–2",
        rowCollapsed: true,
        rowControl: "Expand rows 1–3",
      }),
    );
    await captureFailure(view, "webview-frozen-prefix-outline");
    await view.click('[data-testid^="outline-control-row-"]');
    await view.click('[data-testid^="outline-control-column-"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        return String(
          engine.getOutlineGroups(sheetId, 'row')[0]?.collapsed === false
          && engine.getOutlineGroups(sheetId, 'column')[0]?.collapsed === false
        );
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-frozen-prefix-outline-failure",
    );
    throw new Error(
      `Frozen-prefix outline WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("sets and preserves worksheet tab colors in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const openSheetMenu = async (name: string) => {
      await view.evaluate(`(() => {
        const name = ${JSON.stringify(name)};
        const target = Array.from(
          document.querySelectorAll('[data-testid="sheet-tab"]'),
        ).find((tab) => tab.textContent?.trim() === name);
        if (!(target instanceof HTMLButtonElement)) {
          throw new Error('Missing sheet tab ' + name);
        }
        const rect = target.getBoundingClientRect();
        target.dispatchEvent(new MouseEvent('contextmenu', {
          bubbles: true,
          cancelable: true,
          clientX: rect.left + rect.width / 2,
          clientY: rect.top + rect.height / 2,
        }));
      })()`);
    };

    await openSheetMenu("Sheet1");
    await view.click('[data-testid="sheet-tab-color-menu-item"]');
    await waitForExpression(
      view,
      `String(document.activeElement?.getAttribute('data-testid') === 'sheet-tab-color-none')`,
      "true",
    );
    await pressKey(view, "ArrowRight");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-color') ?? ''`,
      "#ffffff",
    );
    await view.click('[data-testid="sheet-tab-color-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        return engine.createPersistedState().sheets[sheetId]?.tabColor ?? '';
      })()`,
      "#ffffff",
    );
    await waitForExpression(
      view,
      `(() => {
        const indicator = document.querySelector('[data-testid="sheet-tab-color-indicator"]');
        return String(indicator instanceof HTMLElement
          && indicator.getAttribute('data-color') === '#ffffff'
          && getComputedStyle(indicator).boxShadow !== 'none');
      })()`,
      "true",
    );

    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="sheet-tab"]')?.getAttribute('aria-selected') ?? ''`,
      "false",
    );
    await clickButtonByLabel(view, "All sheets");
    await waitForExpression(
      view,
      `(() => {
        const markers = Array.from(document.querySelectorAll(
          '[data-testid="all-sheets-tab-color-marker"]',
        ));
        if (markers.length !== 2) return 'false';
        const white = getComputedStyle(markers[0]);
        const none = getComputedStyle(markers[1]);
        return String(markers[0]?.getAttribute('data-color') === '#ffffff'
          && markers[1]?.getAttribute('data-color') === ''
          && white.borderTopColor !== none.borderTopColor);
      })()`,
      "true",
    );
    await openSheetMenu("Sheet1");
    await view.click('[data-testid="duplicate-sheet-menu-item"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        return engine.getState().sheetOrder
          .map((sheetId) => engine.getSheetTabColor(sheetId) ?? '')
          .join('|');
      })()`,
      "#ffffff|#ffffff|",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab-color-indicator"]').length)`,
      "2",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-sheet-tab-color-failure");
    throw new Error(
      `Sheet tab color WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("autofills a formula through pointer drag events in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 1, "7");
    await setCellInputFromStore(view, 0, 0, "=B1");
    await view.evaluate(`(async () => {
      const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      engine.addCustomFormulaDataValidationRule(session.getState().activeSheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        formula: '=A1=B1',
        allowBlank: false,
      });
    })()`);
    await setSelection(view, 0, 0, 0, 0);

    await view.evaluate(`(() => {
      const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(canvas instanceof HTMLCanvasElement)) {
        throw new Error("Missing grid canvas");
      }

      const rect = canvas.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${ROW_HEADER_WIDTH} + ${DEFAULT_COL_WIDTH} - 1);
      const clientY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${DEFAULT_ROW_HEIGHT} - 1);
      const targetY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${DEFAULT_ROW_HEIGHT} + 6);
      const pointerInit = {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
        button: 0,
        buttons: 1,
        pointerId: 7,
        pointerType: "mouse",
        isPrimary: true,
      };

      canvas.dispatchEvent(new PointerEvent("pointerdown", pointerInit));
      const otherPointerInit = {
        ...pointerInit,
        pointerId: 8,
      };
      document.dispatchEvent(new PointerEvent("pointermove", {
        ...otherPointerInit,
        clientY: targetY,
      }));
      document.dispatchEvent(new PointerEvent("pointerup", {
        ...otherPointerInit,
        buttons: 0,
        clientY: targetY,
      }));
      document.dispatchEvent(new PointerEvent("pointercancel", {
        ...otherPointerInit,
        buttons: 0,
        clientY: targetY,
      }));
      window.__msheetAutofillPointerTest = { pointerInit, targetY };
    })()`);

    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        return getCellData(getActiveSheet().id, 1, 0)?.input ?? '';
      })()`,
      "",
    );

    await view.evaluate(`(() => {
      const drag = window.__msheetAutofillPointerTest;
      if (!drag) {
        throw new Error("Missing active autofill pointer test");
      }

      document.dispatchEvent(new PointerEvent("pointermove", {
        ...drag.pointerInit,
        clientY: drag.targetY,
      }));
      document.dispatchEvent(new PointerEvent("pointerup", {
        ...drag.pointerInit,
        buttons: 0,
        clientY: drag.targetY,
      }));
      delete window.__msheetAutofillPointerTest;
    })()`);

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = session.getState().activeSheetId;
        const rule = engine.getDataValidationRule(sheetId, { row: 1, col: 0 });
        return JSON.stringify({
          input: engine.getCellData(sheetId, 1, 0)?.input ?? '',
          condition: rule?.condition ?? null,
        });
      })()`,
      JSON.stringify({
        input: "=B2",
        condition: {
          kind: "customFormula",
          formula: "=A2=B2",
          formulaAnchor: { row: 1, col: 0 },
        },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autofill-failure");
    throw new Error(
      `Bun WebView autofill test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("finds and replaces cells in a real browser", async () => {
  await ensureWebviewTmpDir();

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
            cells: {
              '0,0': { input: 'old', value: null },
              '0,1': { input: 'old', value: null },
              '0,2': { input: 'keep', value: null },
            },
            borderEdges: {},
            merges: {},
            columnWidths: {},
            rowHeights: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForGridLayoutReady(view);

    await view.evaluate(`(() => {
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'f',
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Find"]'))`,
      "true",
    );

    await view.click('[data-testid="find-query-input"]');
    await view.type("old");
    await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Find All');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Find All button');
      }
      button.click();
    })()`);
    await waitForExpression(
      view,
      `JSON.stringify(Array.from(document.querySelectorAll('[data-testid="find-results"] button'))
        .map((entry) => entry.textContent?.trim() ?? ''))`,
      '["Sheet1!A1old","Sheet1!B1old"]',
    );

    await view.evaluate(`(() => {
      const result = Array.from(document.querySelectorAll('[data-testid="find-results"] button'))
        .find((entry) => entry.textContent?.includes('B1'));
      if (!(result instanceof HTMLButtonElement)) {
        throw new Error('Missing B1 result');
      }
      result.click();
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B1",
    );

    await view.evaluate(`(() => {
      const tab = Array.from(document.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Replace');
      if (!(tab instanceof HTMLButtonElement)) {
        throw new Error('Missing Replace tab');
      }
      tab.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Replace"]'))`,
      "true",
    );
    await view.click('[data-testid="find-replacement-input"]');
    await view.type("new");
    await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Replace All');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Replace All button');
      }
      button.click();
    })()`);

    await waitForExpression(
      view,
      `String(document.body.textContent?.includes('2 replacement(s) made'))`,
      "true",
    );
    await waitForExpression(
      view,
      `JSON.stringify((() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return {};
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cells = data.sheets?.[sheetId]?.cells ?? {};
        return {
          A1: cells['0,0']?.input ?? null,
          B1: cells['0,1']?.input ?? null,
          C1: cells['0,2']?.input ?? null,
        };
      })())`,
      '{"A1":"new","B1":"new","C1":"keep"}',
      6_000,
    );

    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Replace"]'))`,
      "false",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-find-replace-failure");
    throw new Error(
      `Bun WebView Find/Replace test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("inserts and manages chart sheet objects in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "Month");
    await setCellInputFromStore(view, 0, 1, "Revenue");
    await setCellInputFromStore(view, 0, 2, "Cost");
    await setCellInputFromStore(view, 1, 0, "Jan");
    await setCellInputFromStore(view, 1, 1, "10");
    await setCellInputFromStore(view, 1, 2, "4");
    await setCellInputFromStore(view, 2, 0, "Feb");
    await setCellInputFromStore(view, 2, 1, "15");
    await setCellInputFromStore(view, 2, 2, "6");
    await setSelection(view, 0, 0, 2, 2);

    await clickButtonByLabel(view, "Insert chart");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="sheet-object-sheet-object-1"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-1"]')?.textContent?.trim() ?? ''`,
      "Feb",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Revenue",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "15",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Duplicate"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="sheet-object-resize-sheet-object-1-"]').length)`,
      "8",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const object = data.sheetObjects?.['sheet-object-1'];
        return object
          ? JSON.stringify({
              count: Object.keys(data.sheetObjects ?? {}).length,
              source: object.chart?.source,
            })
          : '';
      })()`,
      JSON.stringify({
        count: 1,
        source: {
          kind: "range",
          sheetId: "sheet_1",
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          orientation: "columns",
        },
      }),
    );
    await setCellInputFromStore(view, 2, 1, "24");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-panel"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const select = document.querySelector('[data-testid="chart-editor-source-kind-select"]');
        return select instanceof HTMLSelectElement ? select.value : '';
      })()`,
      "range",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-data-style-options"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "column",
    );
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid^="chart-axis-tick-sheet-object-1-"]'))
        .map((entry) => entry.getAttribute('data-value'))
        .join(',')`,
      "0,5,10,15,20,25",
    );
    await waitForExpression(
      view,
      `(() => {
        const select = document.querySelector('[data-testid="chart-editor-type-select"]');
        return select instanceof HTMLSelectElement ? select.value : '';
      })()`,
      "column",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "bar");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bar",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.type ?? '';
      })()`,
      "bar",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "line");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "line",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-line-sheet-object-1-0"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-point-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.type ?? '';
      })()`,
      "line",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "area");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "area",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-area-sheet-object-1-0"]'))`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "pie");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "pie",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-slice-sheet-object-1-1"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "doughnut");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "doughnut",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="chart-slice-sheet-object-1-0"]')?.getAttribute('d')?.includes('A 0.58 0.58'))`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "scatter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "scatter",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-point-sheet-object-1-0-1"]')?.getAttribute('data-x-value') ?? ''`,
      "2",
    );
    // Scatter charts support independent primary/secondary numeric axes and straight lines.
    await clickByTestId(view, "chart-editor-series-toggle-1");
    await waitForExpression(
      view,
      `(() => {
        const type = document.querySelector('[data-testid="chart-editor-series-type-1"]');
        const axis = document.querySelector('[data-testid="chart-editor-series-axis-1"]');
        return JSON.stringify({
          typeDisabled: type instanceof HTMLSelectElement ? type.disabled : null,
          axisDisabled: axis instanceof HTMLSelectElement ? axis.disabled : null,
        });
      })()`,
      JSON.stringify({ typeDisabled: true, axisDisabled: false }),
    );
    await setTextInputByTestId(view, "chart-editor-series-line-width-1", "3");
    await setSelectValueByTestId(view, "chart-editor-series-axis-1", "secondary");
    await waitForExpression(
      view,
      `(() => {
        const render = document.querySelector('[data-testid="chart-render-sheet-object-1"]');
        const primaryX = document.querySelector('[data-testid="chart-primary-x-value-axis-sheet-object-1"]');
        const secondaryX = document.querySelector('[data-testid="chart-secondary-x-value-axis-sheet-object-1"]');
        const line = document.querySelector('[data-testid="chart-scatter-line-sheet-object-1-1"]');
        const path = line?.querySelector('path');
        return JSON.stringify({
          kind: render?.getAttribute('data-chart-kind'),
          base: render?.getAttribute('data-chart-base-kind'),
          primaryX: !!primaryX,
          secondaryX: !!secondaryX,
          axis: line?.getAttribute('data-axis-group'),
          width: path?.getAttribute('stroke-width'),
        });
      })()`,
      JSON.stringify({
        kind: "combo",
        base: "scatter",
        primaryX: true,
        secondaryX: true,
        axis: "secondary",
        width: "3",
      }),
    );
    await setSelectValueByTestId(view, "chart-editor-series-axis-1", "primary");
    await view.evaluate(`(() => {
      const button = document.querySelector(
        '[data-testid="chart-editor-series-style-reset-1"]',
      );
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error("Missing scatter series style reset");
      }
      button.click();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "scatter",
    );
    await view.evaluate(`(() => {
      const button = document.querySelector('[data-testid="chart-editor-series-toggle-1"]');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error("Missing scatter series toggle");
      }
      button.click();
    })()`);
    await setSelectValueByTestId(view, "chart-editor-type-select", "bar");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bar",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-title-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "Chart 1",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:C3",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="chart-editor-series-row-"]').length)`,
      "2",
    );
    await clickButtonByLabel(view, "Cost color");
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Use Cost color #ea4335"]'))`,
      "true",
    );
    await view.click('button[aria-label="Use Cost color #ea4335"]');
    await waitForExpression(
      view,
      `getComputedStyle(document.querySelector('[data-testid="chart-bar-sheet-object-1-1-0"]')).backgroundColor`,
      "rgb(234, 67, 53)",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.stringify(JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.series ?? null);
      })()`,
      JSON.stringify([
        { color: "#4285f4", sourceIndex: 0 },
        { color: "#ea4335", sourceIndex: 1 },
      ]),
    );
    await setCellInputFromStore(view, 1, 3, "North");
    await setCellInputFromStore(view, 2, 3, "South");
    await setCellInputFromStore(view, 0, 4, "Forecast");
    await setCellInputFromStore(view, 1, 4, "12");
    await setCellInputFromStore(view, 2, 4, "18");
    // Rename a series in place: applies immediately on Enter.
    await clickByTestId(view, "chart-editor-series-toggle-1");
    await setTextInputByTestId(view, "chart-editor-series-name-1", "Expenses");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.stringify(JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.series ?? null);
      })()`,
      JSON.stringify([
        { color: "#4285f4", sourceIndex: 0 },
        { color: "#ea4335", name: "Expenses", sourceIndex: 1 },
      ]),
    );

    // Per-series type and axis choices render as a real combo chart.
    await setSelectValueByTestId(view, "chart-editor-type-select", "column");
    await setSelectValueByTestId(view, "chart-editor-series-type-1", "line");
    await setSelectValueByTestId(view, "chart-editor-series-axis-1", "secondary");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "combo",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-line-sheet-object-1-1"]')?.getAttribute('data-axis-group') ?? ''`,
      "secondary",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-secondary-value-axis-sheet-object-1"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector(
        '[data-testid="chart-editor-secondary-category-axis-toggle"]',
      );
      if (!(input instanceof HTMLInputElement)) {
        throw new Error("Missing secondary category axis toggle");
      }
      input.click();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-secondary-category-axis-sheet-object-1"]')?.getAttribute('data-axis-position') ?? ''`,
      "top",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-secondary-category-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Jan",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector(
        '[data-testid="chart-editor-secondary-category-axis-toggle"]',
      );
      if (input instanceof HTMLInputElement) input.click();
    })()`);
    await setSelectValueByTestId(view, "chart-editor-series-type-1", "scatter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-scatter-sheet-object-1-1"]')?.getAttribute('data-axis-group') ?? ''`,
      "secondary",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-secondary-x-value-axis-sheet-object-1"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-point-sheet-object-1-1-0"]')?.getAttribute('data-x-value') ?? ''`,
      "1",
    );
    await setSelectValueByTestId(view, "chart-editor-series-type-1", "line");
    await setSelectValueByTestId(view, "chart-editor-type-select", "bar");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "combo",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-combo-orientation') ?? ''`,
      "horizontal",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-line-sheet-object-1-1"]')?.getAttribute('data-axis-group') ?? ''`,
      "secondary",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-secondary-value-axis-sheet-object-1"]')?.getAttribute('data-axis-position') ?? ''`,
      "top",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-axis-sheet-object-1"]')?.getAttribute('data-axis-position') ?? ''`,
      "left",
    );
    await view.evaluate(`(() => {
      const details = document.querySelector('[data-testid="chart-editor-axis-options"]');
      if (!(details instanceof HTMLDetailsElement)) {
        throw new Error("Missing chart axis options");
      }
      details.open = true;
    })()`);
    await setTextInputByTestId(view, "chart-editor-axis-minimum", "1");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.minimum ?? '')`,
      "1",
    );
    await setTextInputByTestId(view, "chart-editor-axis-maximum", "100");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.maximum ?? '')`,
      "100",
    );
    await setTextInputByTestId(view, "chart-editor-axis-number-format", "$0.0");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.numberFormat ?? '')`,
      "$0.0",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="chart-editor-axis-logarithmic"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error("Missing primary logarithmic-axis toggle");
      }
      input.click();
    })()`);
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.logarithmic ?? '')`,
      "true",
    );
    await setTextInputByTestId(view, "chart-editor-axis-log-base", "10");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.logBase ?? '')`,
      "10",
    );
    await setSelectValueByTestId(view, "chart-editor-axis-crossing-mode", "custom");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-axis-crossing-value"]'))`,
      "true",
    );
    await setTextInputByTestId(view, "chart-editor-axis-crossing-value", "5");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.axes?.primaryValue?.crossesAt ?? '')`,
      "5",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-axis-crossing-sheet-object-1"]')?.getAttribute('data-axis-scale') ?? ''`,
      "logarithmic",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-axis-crossing-sheet-object-1"]')?.getAttribute('data-crossing-value') ?? ''`,
      "5",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-value-label-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "$1.0",
    );
    await setSelectValueByTestId(view, "chart-editor-series-axis-1", "primary");
    await setSelectValueByTestId(view, "chart-editor-series-type-1", "");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bar",
    );

    // Reorder applies immediately.
    await clickByTestId(view, "chart-editor-series-up-1");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.stringify(JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.series ?? null);
      })()`,
      JSON.stringify([
        { color: "#ea4335", name: "Expenses", sourceIndex: 1 },
        { color: "#4285f4", sourceIndex: 0 },
      ]),
    );

    // Pick X-axis labels from the grid; the range applies only after Done.
    await clickByTestId(view, "chart-editor-category-pick");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-editor-category-range-input"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await setSelection(view, 1, 3, 2, 3);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-category-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "D2:D3",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Jan",
    );
    await clickByTestId(view, "chart-editor-category-range-input-done");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const chart = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart;
        return JSON.stringify(chart?.categorySource ?? null);
      })()`,
      JSON.stringify({
        range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
        sheetId: "sheet_1",
      }),
    );

    // Add a series: values picking arms automatically and applies on release.
    await clickByTestId(view, "chart-editor-series-add");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-series-row-new"]'))`,
      "true",
    );
    await setSelection(view, 1, 4, 2, 4);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-series-values-new"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "E2:E3",
    );
    await clickByTestId(view, "chart-editor-series-values-new-done");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-editor-series-row-new"]'))`,
      "false",
    );

    // Link the new series name to a cell.
    await clickByTestId(view, "chart-editor-series-name-pick-2");
    await setSelection(view, 0, 4, 0, 4);
    await clickByTestId(view, "chart-editor-series-name-2-done");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const chart = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart;
        return JSON.stringify({ categorySource: chart?.categorySource, series: chart?.series });
      })()`,
      JSON.stringify({
        categorySource: {
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
          sheetId: "sheet_1",
        },
        series: [
          { color: "#ea4335", name: "Expenses", sourceIndex: 1 },
          { color: "#4285f4", sourceIndex: 0 },
          {
            color: "#fbbc04",
            nameSource: { cell: { row: 0, col: 4 }, sheetId: "sheet_1" },
            valuesSource: {
              range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
              sheetId: "sheet_1",
            },
          },
        ],
      }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "North",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Expenses",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-2"]')?.textContent?.trim() ?? ''`,
      "Forecast",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-2-1"]')?.getAttribute('data-value') ?? ''`,
      "18",
    );

    // The data range is edited directly in the panel: invalid text errors inline,
    // valid text applies on Enter.
    await setTextInputByTestId(view, "chart-editor-source-range-input", "A1; B1");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-editor-source-range-input"]')?.getAttribute('aria-invalid') ?? ''`,
      "true",
    );
    await setTextInputByTestId(view, "chart-editor-source-range-input", "A1:B3");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:B3",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-bar-sheet-object-1-1-0"]'))`,
      "false",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const source = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.source;
        return source ? JSON.stringify(source.range) : '';
      })()`,
      JSON.stringify({
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      }),
    );

    await clickButtonByLabel(view, "Plot rows as series");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-0"]')?.textContent ?? ''`,
      "Revenue",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-0"]')?.textContent?.trim() ?? ''`,
      "Jan",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-1-0"]')?.getAttribute('data-value') ?? ''`,
      "24",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        return JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.source?.orientation ?? '';
      })()`,
      "rows",
    );

    // Arm source picking, preview a grid selection, then cancel with Escape.
    await clickByTestId(view, "chart-editor-source-pick");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-editor-source-range-input"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await view.evaluate(`new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)))`);
    await setSelection(view, 0, 0, 1, 2);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:C2",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-category-sheet-object-1-1"]'))`,
      "false",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const source = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.source;
        return source ? JSON.stringify(source.range) : '';
      })()`,
      JSON.stringify({
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      }),
    );
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:B3",
    );

    // Pick again and apply explicitly with Done.
    await clickByTestId(view, "chart-editor-source-pick");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-editor-source-range-input"]')?.getAttribute('data-picking') ?? ''`,
      "true",
    );
    await view.evaluate(`new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)))`);
    await setSelection(view, 0, 0, 1, 2);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="chart-editor-source-range-input"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1:C2",
    );
    await clickByTestId(view, "chart-editor-source-range-input-done");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-category-sheet-object-1-1"]')?.textContent ?? ''`,
      "Cost",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-1"]')?.getAttribute('data-value') ?? ''`,
      "4",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const source = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.source;
        return source ? JSON.stringify(source.range) : '';
      })()`,
      JSON.stringify({
        start: { row: 0, col: 0 },
        end: { row: 1, col: 2 },
      }),
    );

    await setTextInputByTestId(view, "chart-editor-title-input", "Sales Mix");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-title-sheet-object-1"]')?.textContent?.trim() ?? ''`,
      "Sales Mix",
    );
    await setCellInputFromStore(
      view,
      1,
      0,
      "January actual revenue with a deliberately long name",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-series-sheet-object-1-0"]')?.getAttribute('title') ?? ''`,
      "January actual revenue with a deliberately long name",
    );

    // A non-overlay legend reserves plot space on its configured side.
    await waitForExpression(
      view,
      `(() => {
        const layout = document.querySelector('[data-testid="chart-legend-layout-sheet-object-1"]');
        const plot = document.querySelector('[data-testid="chart-plot-layout-sheet-object-1"]');
        const legend = document.querySelector('[data-testid="chart-legend-sheet-object-1"]');
        if (!(layout instanceof HTMLElement)
          || !(plot instanceof HTMLElement)
          || !(legend instanceof HTMLElement)) return 'false';
        const layoutRect = layout.getBoundingClientRect();
        const plotRect = plot.getBoundingClientRect();
        const legendRect = legend.getBoundingClientRect();
        return String(
          layout.getAttribute('data-legend-position') === 'right'
          && layout.getAttribute('data-legend-overlay') === 'false'
          && layoutRect.width - plotRect.width >= 60
          && Math.abs(plotRect.right - legendRect.left) <= 2
        );
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const details = document.querySelector('[data-testid="chart-editor-legend-label-options"]');
      if (!(details instanceof HTMLDetailsElement)) {
        throw new Error("Missing legend options");
      }
      details.open = true;
    })()`);
    await setSelectValueByTestId(view, "chart-editor-legend-position", "left");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        return JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart?.legend?.position ?? '';
      })()`,
      "left",
    );
    await waitForExpression(
      view,
      `(() => {
        const plot = document.querySelector('[data-testid="chart-plot-layout-sheet-object-1"]');
        const legend = document.querySelector('[data-testid="chart-legend-sheet-object-1"]');
        if (!(plot instanceof HTMLElement) || !(legend instanceof HTMLElement)) return 'false';
        return String(legend.getBoundingClientRect().right <= plot.getBoundingClientRect().left + 2);
      })()`,
      "true",
    );

    // Overlay mode restores the full plot area and places the legend over it.
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="chart-editor-legend-overlay"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error("Missing chart editor legend overlay toggle");
      }
      input.click();
    })()`);
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.legend?.overlay ?? false)`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const layout = document.querySelector('[data-testid="chart-legend-layout-sheet-object-1"]');
        const plot = document.querySelector('[data-testid="chart-plot-layout-sheet-object-1"]');
        const legend = document.querySelector('[data-testid="chart-legend-sheet-object-1"]');
        if (!(layout instanceof HTMLElement)
          || !(plot instanceof HTMLElement)
          || !(legend instanceof HTMLElement)) return 'false';
        const layoutRect = layout.getBoundingClientRect();
        const plotRect = plot.getBoundingClientRect();
        const legendRect = legend.getBoundingClientRect();
        return String(
          Math.abs(layoutRect.width - plotRect.width) <= 2
          && legendRect.left >= layoutRect.left
          && legendRect.right <= layoutRect.right
        );
      })()`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-legend-position", "topRight");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-legend-sheet-object-1"]')?.getAttribute('data-position') ?? ''`,
      "topRight",
    );
    await waitForExpression(
      view,
      `(() => {
        const plot = document.querySelector('[data-testid="chart-plot-layout-sheet-object-1"]');
        const legend = document.querySelector('[data-testid="chart-legend-sheet-object-1"]');
        if (!(plot instanceof HTMLElement) || !(legend instanceof HTMLElement)) return 'false';
        const plotRect = plot.getBoundingClientRect();
        const legendRect = legend.getBoundingClientRect();
        const label = legend.querySelector('[data-testid="chart-series-sheet-object-1-0"] span:last-child');
        return String(
          legendRect.top >= plotRect.top
          && legendRect.top <= plotRect.top + 8
          && legendRect.right <= plotRect.right
          && label instanceof HTMLElement
          && label.scrollWidth > label.clientWidth
        );
      })()`,
      "true",
    );

    // Per-series fill, line, and marker styling stays durable across chart types.
    await clickByTestId(view, "chart-editor-series-toggle-0");
    await clickButtonByLabel(
      view,
      "January actual revenue with a deliberately long name fill color",
    );
    await setColorInputByTestId(view, "chart-series-fill-color-more-input-0", "#ff8800");
    await setRangeInputByTestId(view, "chart-editor-series-fill-transparency-0", "35");
    await waitForExpression(
      view,
      `JSON.stringify({
        type: document.querySelector('[data-testid="chart-editor-series-fill-transparency-0"]')?.getAttribute('type'),
        value: document.querySelector('[data-testid="chart-editor-series-fill-transparency-0-value"]')?.textContent,
        transparency: JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.series?.[0]?.style?.fill?.transparency,
      })`,
      JSON.stringify({ type: "range", value: "35%", transparency: 0.35 }),
    );
    await clickButtonByLabel(
      view,
      "January actual revenue with a deliberately long name line color",
    );
    await setColorInputByTestId(view, "chart-series-line-color-more-input-0", "#7c3aed");
    await setTextInputByTestId(view, "chart-editor-series-line-width-0", "4");
    await setSelectValueByTestId(view, "chart-editor-series-line-dash-0", "dashDot");
    await setRangeInputByTestId(view, "chart-editor-series-line-transparency-0", "25");
    await setSelectValueByTestId(view, "chart-editor-series-marker-shape-0", "diamond");
    await setTextInputByTestId(view, "chart-editor-series-marker-size-0", "14");
    await clickButtonByLabel(
      view,
      "January actual revenue with a deliberately long name marker fill color",
    );
    await setColorInputByTestId(
      view,
      "chart-series-marker-fill-color-more-input-0",
      "#fbbc04",
    );
    await clickButtonByLabel(
      view,
      "January actual revenue with a deliberately long name marker outline color",
    );
    await setColorInputByTestId(
      view,
      "chart-series-marker-line-color-more-input-0",
      "#111827",
    );
    await waitForExpression(
      view,
      `JSON.stringify(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.series?.[0]?.style ?? {})`,
      JSON.stringify({
        fill: { color: "#ff8800", transparency: 0.35 },
        line: {
          color: "#7c3aed",
          dash: "dashDot",
          transparency: 0.25,
          width: 4,
        },
        marker: {
          fill: { color: "#fbbc04" },
          line: { color: "#111827" },
          shape: "diamond",
          size: 14,
        },
      }),
    );
    await waitForExpression(
      view,
      `(() => {
        const bar = document.querySelector('[data-testid="chart-bar-sheet-object-1-0-0"]');
        if (!(bar instanceof HTMLElement)) return 'false';
        const style = getComputedStyle(bar);
        return String(
          style.backgroundColor === 'rgba(255, 136, 0, 0.65)'
          && style.opacity === '1'
          && style.borderColor === 'rgba(124, 58, 237, 0.75)'
        );
      })()`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "line");
    await waitForExpression(
      view,
      `(() => {
        const line = document.querySelector('[data-testid="chart-line-sheet-object-1-0"] path');
        const marker = document.querySelector('[data-testid="chart-point-sheet-object-1-0-0"]');
        if (!line || !marker) return 'false';
        return String(
          line.getAttribute('stroke') === '#7c3aed'
          && line.getAttribute('stroke-width') === '4'
          && line.getAttribute('stroke-dasharray') === '16 8 4 8'
          && line.getAttribute('stroke-opacity') === '0.75'
          && marker.getAttribute('data-marker-shape') === 'diamond'
          && marker.getAttribute('data-marker-size') === '14'
          && marker.getAttribute('data-marker-fill') === '#fbbc04'
          && marker.getAttribute('data-marker-line') === '#111827'
        );
      })()`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-type-select", "bar");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "bar",
    );

    // Data-label content, formatting, and positioning stay durable and render mechanically.
    await clickCheckboxByTestId(view, "chart-editor-data-labels-toggle");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabels ?? false)`,
      "true",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-category");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showCategoryName ?? false)`,
      "true",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-series");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showSeriesName ?? false)`,
      "true",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-legend-key");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showLegendKey ?? false)`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-label-position", "insideEnd");
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.position ?? ''`,
      "insideEnd",
    );
    await setTextInputByTestId(view, "chart-editor-label-separator", "\\n");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `JSON.stringify(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.separator ?? '')`,
      JSON.stringify("\n"),
    );
    await setTextInputByTestId(view, "chart-editor-label-number-format", "$0.0");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.numberFormat ?? ''`,
      "$0.0",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0"]')?.getAttribute('data-label-text') ?? ''`,
      "January actual revenue with a deliberately long name\nRevenue\n$10.0",
    );
    await waitForExpression(
      view,
      `(() => {
        const label = document.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0"]');
        if (!(label instanceof HTMLElement)) return 'false';
        return String(
          label.getAttribute('data-position') === 'insideEnd'
          && label.style.transform === 'translate(-100%, -50%)'
          && !!label.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0-legend-key"]')
        );
      })()`,
      "true",
    );

    // Pie percentages use the same content model and expose callout leader geometry.
    await setSelectValueByTestId(view, "chart-editor-type-select", "pie");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-render-sheet-object-1"]')?.getAttribute('data-chart-kind') ?? ''`,
      "pie",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-value");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showValue ?? true)`,
      "false",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-series");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showSeriesName ?? true)`,
      "false",
    );
    await clickCheckboxByTestId(view, "chart-editor-label-percentage");
    await waitForExpression(
      view,
      `String(JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.showPercentage ?? false)`,
      "true",
    );
    await setSelectValueByTestId(view, "chart-editor-label-position", "callout");
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.position ?? ''`,
      "callout",
    );
    await setTextInputByTestId(view, "chart-editor-label-separator", " · ");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-data') ?? '{}').sheetObjects?.['sheet-object-1']?.chart?.dataLabelOptions?.separator ?? ''`,
      " · ",
    );
    await setTextInputByTestId(view, "chart-editor-label-number-format", "0.0%");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0"]')?.getAttribute('data-label-text') ?? ''`,
      "Revenue · 71.4%",
    );
    await waitForExpression(
      view,
      `(() => {
        const chart = document.querySelector('[data-testid="chart-render-sheet-object-1"]');
        const label = document.querySelector('[data-testid="chart-data-label-sheet-object-1-0-0"]');
        const leader = document.querySelector('[data-testid="chart-data-label-leader-sheet-object-1-0-0"]');
        if (!(chart instanceof HTMLElement) || !(label instanceof HTMLElement) || !leader) {
          return 'false';
        }
        const chartRect = chart.getBoundingClientRect();
        const labelRect = label.getBoundingClientRect();
        return String(
          label.getAttribute('data-position') === 'callout'
          && labelRect.left >= chartRect.left
          && labelRect.right <= chartRect.right
          && labelRect.top >= chartRect.top
          && labelRect.bottom <= chartRect.bottom
        );
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="chart-editor-legend-toggle"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error("Missing chart editor legend toggle");
      }

      input.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="chart-series-sheet-object-1-0"]'))`,
      "false",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const chart = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.chart;
        return JSON.stringify({
          showLegend: chart?.showLegend,
          title: chart?.title,
        });
      })()`,
      JSON.stringify({
        showLegend: false,
        title: "Sales Mix",
      }),
    );

    await clickCell(view, 14, 8);
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Duplicate"]'))`,
      "false",
    );
    await pointerDragSheetObjectThroughHitTarget(view, "sheet-object-sheet-object-1");
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Duplicate"]'))`,
      "true",
    );

    await beginPointerDragSheetObjectThroughHitTarget(view, "sheet-object-sheet-object-1", {
      deltaX: 40,
      deltaY: 30,
    });
    await waitForExpression(
      view,
      `(() => {
        const drag = window.__msheetSheetObjectDrag;
        if (!drag) return '';
        const object = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        if (!(object instanceof HTMLElement)) return '';

        const rect = object.getBoundingClientRect();
        return String(Math.round(rect.left - drag.previewRect.left))
          + ','
          + String(Math.round(rect.top - drag.previewRect.top));
      })()`,
      "40,30",
    );
    await finishPointerDragSheetObject(view);
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const anchor = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.anchor;
        return anchor
          ? \`\${anchor.cell.row},\${anchor.cell.col},\${anchor.offsetX},\${anchor.offsetY}\`
          : '';
      })()`,
      "2,4,-44,-6",
    );

    await beginPointerDragSheetObjectThroughHitTarget(view, "sheet-object-resize-sheet-object-1-se", {
      deltaX: 30,
      deltaY: 20,
      offsetX: 3,
      offsetY: 3,
      previewTestId: "sheet-object-sheet-object-1",
    });
    await waitForExpression(
      view,
      `(() => {
        const drag = window.__msheetSheetObjectDrag;
        if (!drag) return '';
        const object = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        if (!(object instanceof HTMLElement)) return '';

        const rect = object.getBoundingClientRect();
        return String(Math.round(rect.width - drag.previewRect.width))
          + ','
          + String(Math.round(rect.height - drag.previewRect.height));
      })()`,
      "30,20",
    );
    await finishPointerDragSheetObject(view);
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const anchor = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.anchor;
        return anchor
          ? \`\${anchor.offsetX},\${anchor.offsetY},\${anchor.width},\${anchor.height}\`
          : '';
      })()`,
      "-44,-6,390,260",
    );

    await beginPointerDragSheetObjectThroughHitTarget(view, "sheet-object-resize-sheet-object-1-nw", {
      deltaX: 20,
      deltaY: 10,
      offsetX: 3,
      offsetY: 3,
      previewTestId: "sheet-object-sheet-object-1",
    });
    await waitForExpression(
      view,
      `(() => {
        const drag = window.__msheetSheetObjectDrag;
        if (!drag) return '';
        const object = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        if (!(object instanceof HTMLElement)) return '';

        const rect = object.getBoundingClientRect();
        return String(Math.round(rect.left - drag.previewRect.left))
          + ','
          + String(Math.round(rect.top - drag.previewRect.top))
          + ','
          + String(Math.round(rect.width - drag.previewRect.width))
          + ','
          + String(Math.round(rect.height - drag.previewRect.height));
      })()`,
      "20,10,-20,-10",
    );
    await finishPointerDragSheetObject(view);
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const anchor = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.anchor;
        return anchor
          ? \`\${anchor.cell.row},\${anchor.cell.col},\${anchor.offsetX},\${anchor.offsetY},\${anchor.width},\${anchor.height}\`
          : '';
      })()`,
      "2,4,-24,4,370,250",
    );

    await beginPointerDragSheetObjectThroughHitTarget(view, "sheet-object-sheet-object-1", {
      deltaX: -50,
      deltaY: -40,
    });
    await waitForExpression(
      view,
      `(() => {
        const drag = window.__msheetSheetObjectDrag;
        if (!drag) return '';
        const object = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        if (!(object instanceof HTMLElement)) return '';

        const rect = object.getBoundingClientRect();
        return String(Math.round(rect.left - drag.previewRect.left))
          + ','
          + String(Math.round(rect.top - drag.previewRect.top));
      })()`,
      "-50,-40",
    );
    await finishPointerDragSheetObject(view);
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const anchor = JSON.parse(raw).sheetObjects?.['sheet-object-1']?.anchor;
        return anchor
          ? \`\${anchor.cell.row},\${anchor.cell.col},\${anchor.offsetX},\${anchor.offsetY},\${anchor.width},\${anchor.height}\`
          : '';
      })()`,
      "0,3,26,12,370,250",
    );

    await clickButtonByLabel(view, "Duplicate");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="sheet-object-sheet-object-"]').length)`,
      "2",
    );
    await clickButtonByLabel(view, "Delete");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="sheet-object-sheet-object-"]').length)`,
      "1",
    );

    await pointerDragSheetObjectThroughHitTarget(view, "sheet-object-sheet-object-1");
    await clickButtonByLabel(view, "Delete");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="sheet-object-sheet-object-"]').length)`,
      "0",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        return String(Object.keys(data.sheetObjects ?? {}).length);
      })()`,
      "0",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-chart-objects-failure");
    throw new Error(
      `Bun WebView chart objects test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 35_000);

test("creates a PivotTable with every field area empty", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll(
        '[role="dialog"][aria-label="Create PivotTable"] h3',
      )).some((heading) => heading.textContent?.trim() === 'Initial field layout'))`,
      "false",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const model = session.pivotTables.getFieldListReadModel();
        const region = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.region
          : null;
        return JSON.stringify({
          areas: model
            ? Object.fromEntries(Object.entries(model.areas).map(
                ([area, items]) => [area, items.length],
              ))
            : null,
          fieldAreaItemCount: document.querySelectorAll(
            '[data-pivot-drop-item]',
          ).length,
          range: region?.range ?? null,
        });
      })()`,
      JSON.stringify({
        areas: { filters: 0, columns: 0, rows: 0, values: 0 },
        fieldAreaItemCount: 0,
        range: {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-empty-pivot-table-failure",
    );
    throw new Error(
      `Bun WebView empty PivotTable test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 35_000);

test("expands the destination worksheet when a PivotTable grows past its edge", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 700,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      runtime.getSpreadsheetRuntime().engine.addSheet('Sibling');
    })()`);

    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const options = document.querySelectorAll('input[name="pivot-destination"]');
      const existingSheet = options[1];
      if (!(existingSheet instanceof HTMLInputElement)) {
        throw new Error('Missing existing-worksheet destination option');
      }
      existingSheet.click();
    })()`);
    await setTextInputByTestId(view, "pivot-table-destination-anchor", "Z100");
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const [targetSheetId, siblingSheetId] = engine.getState().sheetOrder;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const region = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.region
          : null;
        const targetSize = targetSheetId
          ? engine.getSheetGridSize(targetSheetId)
          : null;
        const siblingSize = siblingSheetId
          ? engine.getSheetGridSize(siblingSheetId)
          : null;
        const rendererSize = session.grid.getGridSize();
        return JSON.stringify({
          grewRows: !!region && !!targetSize
            && targetSize.rows === region.range.end.row + 1
            && targetSize.rows > 100,
          grewCols: !!region && !!targetSize
            && targetSize.cols === region.range.end.col + 1
            && targetSize.cols > 26,
          rendererMatches: !!targetSize
            && rendererSize.rows === targetSize.rows
            && rendererSize.cols === targetSize.cols,
          siblingSize,
        });
      })()`,
      JSON.stringify({
        grewRows: true,
        grewCols: true,
        rendererMatches: true,
        siblingSize: { rows: 100, cols: 26 },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-sheet-expansion-failure",
    );
    throw new Error(
      `PivotTable sheet expansion WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("expands and collapses PivotTable row members in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[aria-label="Collapse East"]'))`,
      "true",
    );

    await view.click('[aria-label="Collapse East"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const hiddenChild = state?.result?.cells.find((cell) => (
          cell.coordinates.row.at(-1)?.value === 'Cambridge'
          && cell.coordinates.column.length === 0
        ));
        const button = document.querySelector('[aria-label="Expand East"]');
        const buttonRect = button instanceof HTMLButtonElement
          ? button.getBoundingClientRect()
          : null;
        const buttonIcon = button instanceof HTMLButtonElement
          ? button.querySelector(
              '[data-testid="pivot-table-member-expansion-icon"]',
            )
          : null;
        const collapsedIds = pivotTable?.definition.collapsedRowMemberIds ?? [];
        return JSON.stringify({
          collapsedCount: collapsedIds.length,
          collapsedIsEast: collapsedIds[0] === state?.result?.rowTree[0]?.id,
          end: state?.region?.range.end ?? null,
          parent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 0)?.value)
            : null,
          childCell: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 1)?.value)
            : null,
          groupValue: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 2)?.value)
            : null,
          nextParent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 0)?.value)
            : null,
          hiddenChildValue: plain(hiddenChild?.value),
          expandButton: button instanceof HTMLButtonElement
            ? button.getAttribute('aria-expanded')
            : null,
          buttonSize: buttonRect
            ? {
                height: Math.round(buttonRect.height),
                width: Math.round(buttonRect.width),
              }
            : null,
          buttonCornerRadius: button instanceof HTMLButtonElement
            ? getComputedStyle(button).borderTopLeftRadius
            : null,
          iconStrokeCount: buttonIcon?.childElementCount ?? 0,
        });
      })()`,
      JSON.stringify({
        collapsedCount: 1,
        collapsedIsEast: true,
        end: { row: 3, col: 2 },
        parent: "East",
        childCell: null,
        groupValue: 30,
        nextParent: "West",
        hiddenChildValue: 10,
        expandButton: "false",
        buttonSize: { height: 16, width: 16 },
        buttonCornerRadius: "0px",
        iconStrokeCount: 2,
      }),
    );
    await captureFailure(view, "pivot-row-member-collapsed");

    await view.click('[aria-label="Expand East"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          collapsed: pivotTable?.definition.collapsedRowMemberIds ?? [],
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          child: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 2, 1)?.value ?? null
            : null,
          collapseButton: !!document.querySelector(
            '[aria-label="Collapse East"]',
          ),
        });
      })()`,
      JSON.stringify({
        collapsed: [],
        end: { row: 4, col: 2 },
        child: "Cambridge",
        collapseButton: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-row-member-collapse-failure",
    );
    throw new Error(
      `Bun WebView PivotTable row-member collapse test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("expands and collapses PivotTable column members in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Year", "Quarter", "Sales"],
      ["East", "FY25", "Q1", "20"],
      ["East", "FY25", "Q2", "10"],
      ["West", "FY25", "Q1", "5"],
      ["West", "FY26", "Q1", "7"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 4, 3);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const pivotTables = binding.getSpreadsheetSessionRuntimeBinding()
        .session.pivotTables;
      let model = pivotTables.getFieldListReadModel();
      const yearMove = model?.areas.rows
        .find((item) => item.fieldId === 'pivot-source-1:field:2')
        ?.moveCommands.find((option) => option.area === 'columns')?.command;
      if (!yearMove || !pivotTables.dispatchFieldCommand(yearMove).ok) {
        throw new Error('Expected Year to move to Columns');
      }
      model = pivotTables.getFieldListReadModel();
      const quarterMove = model?.areas.rows
        .find((item) => item.fieldId === 'pivot-source-1:field:3')
        ?.moveCommands.find((option) => option.area === 'columns')?.command;
      if (!quarterMove || !pivotTables.dispatchFieldCommand(quarterMove).ok) {
        throw new Error('Expected Quarter to move to Columns');
      }
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[aria-label="Collapse FY25"]'))`,
      "true",
    );

    await view.click('[aria-label="Collapse FY25"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const hiddenChild = state?.result?.cells.find((cell) => (
          cell.coordinates.row.some((member) => member.value === 'East')
          && cell.coordinates.column.at(-1)?.value === 'Q2'
        ));
        const button = document.querySelector('[aria-label="Expand FY25"]');
        const buttonRect = button instanceof HTMLButtonElement
          ? button.getBoundingClientRect()
          : null;
        const buttonIcon = button instanceof HTMLButtonElement
          ? button.querySelector(
              '[data-testid="pivot-table-member-expansion-icon"]',
            )
          : null;
        const collapsedIds =
          pivotTable?.definition.collapsedColumnMemberIds ?? [];
        return JSON.stringify({
          collapsedCount: collapsedIds.length,
          collapsedIsFy25:
            collapsedIds[0] === state?.result?.columnTree[0]?.id,
          end: state?.region?.range.end ?? null,
          parent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 0, 1)?.value)
            : null,
          childCell: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 1)?.value)
            : null,
          eastGroupValue: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 3, 1)?.value)
            : null,
          westGroupValue: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 4, 1)?.value)
            : null,
          hiddenChildValue: plain(hiddenChild?.value),
          expandButton: button instanceof HTMLButtonElement
            ? button.getAttribute('aria-expanded')
            : null,
          buttonAxis: button instanceof HTMLButtonElement
            ? button.getAttribute('data-member-axis')
            : null,
          buttonSize: buttonRect
            ? {
                height: Math.round(buttonRect.height),
                width: Math.round(buttonRect.width),
              }
            : null,
          buttonCornerRadius: button instanceof HTMLButtonElement
            ? getComputedStyle(button).borderTopLeftRadius
            : null,
          iconStrokeCount: buttonIcon?.childElementCount ?? 0,
        });
      })()`,
      JSON.stringify({
        collapsedCount: 1,
        collapsedIsFy25: true,
        end: { row: 5, col: 3 },
        parent: "FY25",
        childCell: null,
        eastGroupValue: 30,
        westGroupValue: 5,
        hiddenChildValue: 10,
        expandButton: "false",
        buttonAxis: "column",
        buttonSize: { height: 16, width: 16 },
        buttonCornerRadius: "0px",
        iconStrokeCount: 2,
      }),
    );
    await captureFailure(view, "pivot-column-member-collapsed");

    await view.click('[aria-label="Expand FY25"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          collapsed: pivotTable?.definition.collapsedColumnMemberIds ?? [],
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          child: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 1)?.value ?? null
            : null,
          collapseButton: !!document.querySelector(
            '[aria-label="Collapse FY25"]',
          ),
        });
      })()`,
      JSON.stringify({
        collapsed: [],
        end: { row: 5, col: 4 },
        child: "Q1",
        collapseButton: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-column-member-collapse-failure",
    );
    throw new Error(
      `Bun WebView PivotTable column-member collapse test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("keeps PivotTable value conditional formats attached to their semantic measure", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await setSelectValueByTestId(view, "pivot-report-layout-mode", "compact");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        return Object.values(engine.getPivotTables())[0]?.definition.reportLayout ?? null;
      })()`,
      "compact",
    );
    await clickCell(view, 2, 1);
    await clickButtonByLabel(view, "Conditional formatting");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]'))`,
      "true",
    );
    await clickButtonByLabel(view, "New rule");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="conditional-format-apply-scope"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "conditional-format-apply-scope",
      "pivotTableValues",
    );
    await waitForExpression(
      view,
      `JSON.stringify((() => {
        const range = document.querySelector('input[aria-label="Apply to range"]');
        const scope = document.querySelector('[data-testid="conditional-format-apply-scope"]');
        return {
          disabled: range instanceof HTMLInputElement ? range.disabled : false,
          label: scope instanceof HTMLSelectElement
            ? scope.selectedOptions[0]?.textContent?.trim() ?? ''
            : '',
        };
      })())`,
      JSON.stringify({
        disabled: true,
        label: "All cells showing Sum of Sales values in PivotTable1",
      }),
    );
    await clickButtonByText(view, "Add rule");

    const semanticCoverageExpression = `(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivotTable = Object.values(engine.getPivotTables())[0];
      const state = pivotTable
        ? engine.getPivotTableResultState(pivotTable.id)
        : null;
      const rule = pivotTable
        ? engine.getSheet(pivotTable.sheetId)?.conditionalFormats?.[0]
        : null;
      const semanticCells = (state?.layout?.cells ?? [])
        .filter((cell) => cell.coordinates?.measureId === rule?.scope?.measureId)
        .map((cell) => String(state.region.anchor.row + cell.offset.row)
          + ',' + String(state.region.anchor.col + cell.offset.col))
        .sort();
      const coveredCells = (rule?.ranges ?? []).flatMap((range) => {
        const cells = [];
        for (let row = range.start.row; row <= range.end.row; row += 1) {
          for (let col = range.start.col; col <= range.end.col; col += 1) {
            cells.push(String(row) + ',' + String(col));
          }
        }
        return cells;
      }).sort();
      return JSON.stringify({
        layout: pivotTable?.definition.reportLayout ?? null,
        scope: rule?.scope ?? null,
        coverageMatches: JSON.stringify(coveredCells) === JSON.stringify(semanticCells),
      });
    })()`;
    await waitForExpression(
      view,
      semanticCoverageExpression,
      JSON.stringify({
        layout: "compact",
        scope: {
          kind: "pivotTableValues",
          pivotTableId: "pivot-table-1",
          measureId: "pivot-source-1:measure:1",
        },
        coverageMatches: true,
      }),
    );

    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const pivotTables = binding.getSpreadsheetSessionRuntimeBinding().session.pivotTables;
      const model = pivotTables.getFieldListReadModel();
      if (!model) throw new Error('Missing PivotTable field-list read model');
      const result = pivotTables.dispatchCommand({
        kind: 'setPivotTableReportLayout',
        pivotTableId: model.pivotTableId,
        layout: 'tabular',
      });
      if (!result.ok) throw new Error('Failed to switch PivotTable layout');
    })()`);
    await waitForExpression(
      view,
      semanticCoverageExpression,
      JSON.stringify({
        layout: "tabular",
        scope: {
          kind: "pivotTableValues",
          pivotTableId: "pivot-table-1",
          measureId: "pivot-source-1:measure:1",
        },
        coverageMatches: true,
      }),
    );
    await captureFailure(view, "pivot-conditional-format-semantic-scope");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-conditional-format-scope-failure",
    );
    throw new Error(
      `Bun WebView PivotTable conditional-format scope test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("selects semantic PivotTable values across report-layout changes", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    const rows = [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    const selectionExpression = `(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      return JSON.stringify(binding.getSpreadsheetSessionRuntimeBinding().session.getState().selection);
    })()`;
    await rightClickCell(view, 1, 2);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu-select-pivot-trigger"]'))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-select-pivot-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu-select-pivot"]'))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-select-pivot-values"]');
    await waitForExpression(
      view,
      selectionExpression,
      JSON.stringify({
        activeCell: { row: 1, col: 2 },
        ranges: [{ start: { row: 1, col: 2 }, end: { row: 4, col: 2 } }],
      }),
    );

    await setSelectValueByTestId(view, "pivot-report-layout-mode", "compact");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        return Object.values(engine.getPivotTables())[0]?.definition.reportLayout ?? null;
      })()`,
      "compact",
    );
    await rightClickCell(view, 2, 1);
    await view.click('[data-testid="grid-context-menu-select-pivot-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu-select-pivot"]'))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-select-pivot-values"]');
    await waitForExpression(
      view,
      selectionExpression,
      JSON.stringify({
        activeCell: { row: 2, col: 1 },
        ranges: [
          { start: { row: 2, col: 1 }, end: { row: 3, col: 1 } },
          { start: { row: 5, col: 1 }, end: { row: 6, col: 1 } },
        ],
      }),
    );
    await captureFailure(view, "pivot-semantic-values-selection");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-semantic-selection-failure",
    );
    throw new Error(
      `Bun WebView PivotTable semantic selection test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("duplicates a PivotTable as an independent report with a shared source", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await clickButtonByLabel(view, "PivotTable actions");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-duplicate"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-table-duplicate"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="duplicate-pivot-table-dialog"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-destination-anchor"]')?.value ?? ''`,
      "A6",
    );
    await view.click('[data-testid="duplicate-pivot-table-submit"]');

    const reportIdentityExpression = `(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      return JSON.stringify({
        reports: Object.values(engine.getPivotTables()).map((pivotTable) => ({
          id: pivotTable.id,
          name: pivotTable.name,
          sourceId: pivotTable.sourceId,
          anchor: {
            row: pivotTable.anchor.row,
            col: pivotTable.anchor.col,
          },
          layout: pivotTable.definition.reportLayout,
        })),
        sourceCount: Object.keys(engine.getPivotSources()).length,
      });
    })()`;
    await waitForExpression(
      view,
      reportIdentityExpression,
      JSON.stringify({
        reports: [
          {
            id: "pivot-table-1",
            name: "PivotTable1",
            sourceId: "pivot-source-1",
            anchor: { row: 0, col: 0 },
            layout: "tabular",
          },
          {
            id: "pivot-table-2",
            name: "PivotTable2",
            sourceId: "pivot-source-1",
            anchor: { row: 5, col: 0 },
            layout: "tabular",
          },
        ],
        sourceCount: 1,
      }),
    );

    await setSelectValueByTestId(view, "pivot-report-layout-mode", "compact");
    await waitForExpression(
      view,
      reportIdentityExpression,
      JSON.stringify({
        reports: [
          {
            id: "pivot-table-1",
            name: "PivotTable1",
            sourceId: "pivot-source-1",
            anchor: { row: 0, col: 0 },
            layout: "tabular",
          },
          {
            id: "pivot-table-2",
            name: "PivotTable2",
            sourceId: "pivot-source-1",
            anchor: { row: 5, col: 0 },
            layout: "compact",
          },
        ],
        sourceCount: 1,
      }),
    );
    await captureFailure(view, "pivot-duplicate-shared-source");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-duplicate-failure",
    );
    throw new Error(
      `Bun WebView PivotTable duplicate test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("switches PivotTable report layouts in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["East", "Cambridge", "10"],
      ["West", "Miami", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await setSelectValueByTestId(
      view,
      "pivot-report-layout-mode",
      "compact",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const select = document.querySelector(
          '[data-testid="pivot-report-layout-mode"]',
        );
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          layout: pivotTable?.definition.reportLayout ?? null,
          mode: select instanceof HTMLSelectElement ? select.value : '',
          header: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 0, 0)?.value)
            : null,
          group: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 0)?.value)
            : null,
          child: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 0)?.value)
            : null,
          indent: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 2, 0)?.format?.indent
              ?? 0
            : 0,
          value: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 1)?.value)
            : null,
        });
      })()`,
      JSON.stringify({
        end: { row: 6, col: 1 },
        layout: "compact",
        mode: "compact",
        header: "Row Labels",
        group: "East",
        child: "Boston",
        indent: 3,
        value: 20,
      }),
    );
    await captureFailure(view, "pivot-report-layout-compact");

    await setSelectValueByTestId(
      view,
      "pivot-report-layout-mode",
      "outline",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          layout: pivotTable?.definition.reportLayout ?? null,
          group: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 0)?.value)
            : null,
          child: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 1)?.value)
            : null,
          value: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 2)?.value)
            : null,
        });
      })()`,
      JSON.stringify({
        end: { row: 6, col: 2 },
        layout: "outline",
        group: "East",
        child: "Boston",
        value: 20,
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-report-layout-mode",
      "tabular",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const value = pivotTable
          ? engine.getCellData(pivotTable.sheetId, 1, 2)?.value ?? null
          : null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          layout: pivotTable?.definition.reportLayout ?? null,
          member: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 1)?.value ?? null
            : null,
          value: value && typeof value === 'object' && 'value' in value
            ? Number(value.value)
            : value,
        });
      })()`,
      JSON.stringify({
        end: { row: 4, col: 2 },
        layout: "tabular",
        member: "Boston",
        value: 20,
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-repeat-item-labels-mode",
      "doNotRepeat",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const select = document.querySelector(
          '[data-testid="pivot-repeat-item-labels-mode"]',
        );
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const valueCell = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.layout.cells.find(
              (cell) => cell.offset.row === 2 && cell.offset.col === 2,
            )
          : null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          repeat: pivotTable?.definition.repeatItemLabels ?? null,
          mode: select instanceof HTMLSelectElement ? select.value : '',
          firstParent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 0)?.value)
            : null,
          repeatedParent: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 0)?.value)
            : null,
          child: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 1)?.value)
            : null,
          value: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 2, 2)?.value)
            : null,
          coordinates: valueCell?.coordinates?.row.map(
            (member) => member.value,
          ) ?? null,
        });
      })()`,
      JSON.stringify({
        end: { row: 4, col: 2 },
        repeat: false,
        mode: "doNotRepeat",
        firstParent: "East",
        repeatedParent: null,
        child: "Cambridge",
        value: 10,
        coordinates: ["East", "Cambridge"],
      }),
    );
    await captureFailure(view, "pivot-repeat-item-labels");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-report-layout-failure",
    );
    throw new Error(
      `Bun WebView PivotTable report-layout test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("adds the same source field as independent PivotTable value measures", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const select = document.querySelector(
          '[data-testid="pivot-add-pivot-source-1\\\\:field\\\\:3"]',
        );
        return select instanceof HTMLSelectElement
          ? Array.from(select.options).map((option) => option.text).join('|')
          : '';
      })()`,
      "Add to…|Filters|Columns|Rows|Values (add another)",
    );

    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:3",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        return JSON.stringify({
          busy: document.querySelector(
            '[data-testid="pivot-table-field-list"]',
          )?.getAttribute('aria-busy'),
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          measures: pivotTable?.definition.measures.map((measure) => ({
            id: measure.id,
            sourceFieldId: measure.sourceFieldId,
            caption: measure.caption,
            summarizeBy: measure.summarizeBy,
          })) ?? [],
          header: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 0, 3)?.value)
            : null,
          value: pivotTable
            ? plain(engine.getCellData(pivotTable.sheetId, 1, 3)?.value)
            : null,
        });
      })()`,
      JSON.stringify({
        busy: "false",
        end: { row: 3, col: 3 },
        measures: [
          {
            id: "pivot-source-1:measure:1",
            sourceFieldId: "pivot-source-1:field:2",
            caption: "Sum of Units",
            summarizeBy: "sum",
          },
          {
            id: "pivot-source-1:measure:2",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "Sum of Sales",
            summarizeBy: "sum",
          },
          {
            id: "pivot-source-1:measure:3",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "Sum of Sales2",
            summarizeBy: "sum",
          },
        ],
        header: "Sum of Sales2",
        value: 20,
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales2",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-table-value-field-settings-dialog"]',
      ))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "pivot-table-measure-caption-input",
    );
    await view.evaluate(`(() => {
      const save = document.querySelector(
        '[data-testid="pivot-table-measure-caption-submit"]',
      );
      if (!(save instanceof HTMLButtonElement)) {
        throw new Error('Missing Value Field Settings save button');
      }
      save.focus();
    })()`);
    await pressKey(view, "Tab");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "pivot-table-measure-caption-input",
    );
    await view.evaluate(`(() => {
      const target = document.activeElement;
      if (!(target instanceof HTMLElement)) {
        throw new Error('Missing active Value Field Settings control');
      }
      target.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'Tab',
        code: 'Tab',
        shiftKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "pivot-table-measure-caption-submit",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% of Grand Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentOfGrandTotal",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const cell = (row, col) => pivotTable
          ? engine.getCellData(pivotTable.sheetId, row, col)
          : null;
        return JSON.stringify({
          dialogOpen: !!document.querySelector(
            '[data-testid="pivot-table-value-field-settings-dialog"]',
          ),
          busy: document.querySelector(
            '[data-testid="pivot-table-field-list"]',
          )?.getAttribute('aria-busy'),
          measure: pivotTable?.definition.measures[2] ?? null,
          rawEast: plain(cell(1, 2)?.value),
          percentEast: plain(cell(1, 3)?.value),
          percentWest: plain(cell(2, 3)?.value),
          percentGrandTotal: plain(cell(3, 3)?.value),
          displayFormat: cell(1, 3)?.format?.displayFormat ?? null,
        });
      })()`,
      JSON.stringify({
        dialogOpen: false,
        busy: "false",
        measure: {
          id: "pivot-source-1:measure:3",
          sourceFieldId: "pivot-source-1:field:3",
          caption: "% of Grand Total",
          summarizeBy: "sum",
          displayFormat: "0.00%",
          valueCalculation: { kind: "percentOfGrandTotal" },
        },
        rawEast: 20,
        percentEast: 0.4,
        percentWest: 0.6,
        percentGrandTotal: 1,
        displayFormat: "0.00%",
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for % of Grand Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector(
          '[data-testid="pivot-table-value-field-settings-dialog"]',
        );
        const selector = dialog?.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const format = dialog?.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          showValuesAs: selector instanceof HTMLSelectElement
            ? selector.value
            : null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        showValuesAs: "percentOfGrandTotal",
        format: "123Percent",
      }),
    );
    await captureFailure(view, "pivot-percent-of-grand-total");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-percent-of-grand-total-failure",
    );
    throw new Error(
      `Bun WebView Percent of Grand Total test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("shows PivotTable values as percent of row and column totals", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Product", "Sales"],
      ["East", "A", "20"],
      ["East", "B", "30"],
      ["West", "A", "50"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[role="dialog"][aria-label="Create PivotTable"]',
      ))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-table-field-list"]',
      ))`,
      "true",
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:2",
      "columns",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          rows: model?.areas.rows.map((item) => item.label) ?? [],
          columns: model?.areas.columns.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        rows: ["Region"],
        columns: ["Product"],
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:3",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        values: ["Sum of Sales", "Sum of Sales2"],
      }),
    );
    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:3",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        values: ["Sum of Sales", "Sum of Sales2", "Sum of Sales3"],
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales2",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% of Row Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentOfRowTotal",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          dialogOpen: !!document.querySelector(
            '[data-testid="pivot-table-value-field-settings-dialog"]',
          ),
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        dialogOpen: false,
        busy: false,
        values: ["Sum of Sales", "% of Row Total", "Sum of Sales3"],
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales3",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% of Column Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentOfColumnTotal",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const rounded = (value) => {
          const number = plain(value);
          return typeof number === 'number'
            ? Math.round(number * 1_000_000) / 1_000_000
            : number;
        };
        const findValue = (measureId, row, column, role) => {
          const cell = result?.cells.find((candidate) => (
            candidate.coordinates.measureId === measureId
            && (!role || candidate.role === role)
            && JSON.stringify(
              candidate.coordinates.row.map((member) => member.value),
            ) === JSON.stringify(row)
            && JSON.stringify(
              candidate.coordinates.column.map((member) => member.value),
            ) === JSON.stringify(column)
          ));
          return rounded(cell?.value ?? null);
        };
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          dialogOpen: !!document.querySelector(
            '[data-testid="pivot-table-value-field-settings-dialog"]',
          ),
          busy: model?.isComputing ?? null,
          measures: pivotTable?.definition.measures ?? [],
          rawEastA: findValue(
            'pivot-source-1:measure:1',
            ['East'],
            ['A'],
          ),
          rowEastA: findValue(
            'pivot-source-1:measure:2',
            ['East'],
            ['A'],
          ),
          rowEastB: findValue(
            'pivot-source-1:measure:2',
            ['East'],
            ['B'],
          ),
          rowWestA: findValue(
            'pivot-source-1:measure:2',
            ['West'],
            ['A'],
          ),
          rowGrandEast: findValue(
            'pivot-source-1:measure:2',
            ['East'],
            [],
            'rowGrandTotal',
          ),
          columnEastA: findValue(
            'pivot-source-1:measure:3',
            ['East'],
            ['A'],
          ),
          columnWestA: findValue(
            'pivot-source-1:measure:3',
            ['West'],
            ['A'],
          ),
          columnEastB: findValue(
            'pivot-source-1:measure:3',
            ['East'],
            ['B'],
          ),
          columnGrandA: findValue(
            'pivot-source-1:measure:3',
            [],
            ['A'],
            'columnGrandTotal',
          ),
        });
      })()`,
      JSON.stringify({
        dialogOpen: false,
        busy: false,
        measures: [
          {
            id: "pivot-source-1:measure:1",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "Sum of Sales",
            summarizeBy: "sum",
          },
          {
            id: "pivot-source-1:measure:2",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "% of Row Total",
            summarizeBy: "sum",
            displayFormat: "0.00%",
            valueCalculation: { kind: "percentOfRowTotal" },
          },
          {
            id: "pivot-source-1:measure:3",
            sourceFieldId: "pivot-source-1:field:3",
            caption: "% of Column Total",
            summarizeBy: "sum",
            displayFormat: "0.00%",
            valueCalculation: { kind: "percentOfColumnTotal" },
          },
        ],
        rawEastA: 20,
        rowEastA: 0.4,
        rowEastB: 0.6,
        rowWestA: 1,
        rowGrandEast: 1,
        columnEastA: 0.285714,
        columnWestA: 0.714286,
        columnEastB: 1,
        columnGrandA: 1,
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for % of Row Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const selector = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        return JSON.stringify({
          value: selector instanceof HTMLSelectElement
            ? selector.value
            : null,
          options: selector instanceof HTMLSelectElement
            ? Array.from(selector.options)
                .map((option) => option.text)
                .join('|')
            : null,
        });
      })()`,
      JSON.stringify({
        value: "percentOfRowTotal",
        options: [
          "No calculation",
          "% of Grand Total",
          "% of Row Total",
          "% of Column Total",
          "% of Parent Row Total",
          "% of Parent Column Total",
          "Difference From",
          "% Difference From",
          "Running Total",
          "% Running Total",
          "Rank Smallest to Largest",
          "Rank Largest to Smallest",
        ].join("|"),
      }),
    );
    await captureFailure(view, "pivot-percent-row-column-totals");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-percent-row-column-totals-failure",
    );
    throw new Error(
      `Bun WebView PivotTable row/column percentage test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("shows PivotTable values as percent of parent row and column totals", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "City", "Year", "Quarter", "Sales"],
      ["East", "Boston", "FY25", "Q1", "10"],
      ["East", "Boston", "FY25", "Q2", "30"],
      ["East", "Boston", "FY26", "Q1", "10"],
      ["East", "Cambridge", "FY25", "Q1", "10"],
      ["West", "Miami", "FY25", "Q1", "40"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 5, 4);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[role="dialog"][aria-label="Create PivotTable"]',
      ))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-table-field-list"]',
      ))`,
      "true",
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:3",
      "columns",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          rows: model?.areas.rows.map((item) => item.label) ?? [],
          columns: model?.areas.columns.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        rows: ["Region", "City", "Quarter"],
        columns: ["Year"],
      }),
    );
    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:4",
      "columns",
      1,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          rows: model?.areas.rows.map((item) => item.label) ?? [],
          columns: model?.areas.columns.map((item) => item.label) ?? [],
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        rows: ["Region", "City"],
        columns: ["Year", "Quarter"],
        values: ["Sum of Sales"],
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:5",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        values: ["Sum of Sales", "Sum of Sales2"],
      }),
    );
    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:5",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        values: ["Sum of Sales", "Sum of Sales2", "Sum of Sales3"],
      }),
    );

    await configurePivotValueField(
      view,
      "Sum of Sales2",
      "% of Parent Row Total",
      "percentOfParentRowTotal",
    );
    await configurePivotValueField(
      view,
      "Sum of Sales3",
      "% of Parent Column Total",
      "percentOfParentColumnTotal",
    );

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const rounded = (value) => {
          const number = plain(value);
          return typeof number === 'number'
            ? Math.round(number * 1_000_000) / 1_000_000
            : number;
        };
        const hasCoordinates = (cell, measureId, row, column) => (
          cell.coordinates.measureId === measureId
          && JSON.stringify(
            cell.coordinates.row.map((member) => member.value),
          ) === JSON.stringify(row)
          && JSON.stringify(
            cell.coordinates.column.map((member) => member.value),
          ) === JSON.stringify(column)
        );
        const findValue = (measureId, row, column, role) => {
          const cell = result?.cells.find((candidate) => (
            hasCoordinates(candidate, measureId, row, column)
            && (!role || candidate.role === role)
          ));
          return rounded(cell?.value ?? null);
        };
        const findGroupValue = (measureId, row, column) => {
          const cell = result?.groupCells.find((candidate) => (
            hasCoordinates(candidate, measureId, row, column)
          ));
          return rounded(cell?.value ?? null);
        };
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          definition: pivotTable
            ? {
                rows: pivotTable.definition.rowFieldIds,
                columns: pivotTable.definition.columnFieldIds,
                measures: pivotTable.definition.measures,
              }
            : null,
          rawBostonQ1: findValue(
            'pivot-source-1:measure:1',
            ['East', 'Boston'],
            ['FY25', 'Q1'],
          ),
          parentRowBostonQ1: findValue(
            'pivot-source-1:measure:2',
            ['East', 'Boston'],
            ['FY25', 'Q1'],
          ),
          parentColumnBostonQ1: findValue(
            'pivot-source-1:measure:3',
            ['East', 'Boston'],
            ['FY25', 'Q1'],
          ),
          parentRowBostonGrand: findValue(
            'pivot-source-1:measure:2',
            ['East', 'Boston'],
            [],
            'rowGrandTotal',
          ),
          parentColumnQ1Grand: findValue(
            'pivot-source-1:measure:3',
            [],
            ['FY25', 'Q1'],
            'columnGrandTotal',
          ),
          parentRowEastFy25Group: findGroupValue(
            'pivot-source-1:measure:2',
            ['East'],
            ['FY25'],
          ),
          parentColumnEastFy25Group: findGroupValue(
            'pivot-source-1:measure:3',
            ['East'],
            ['FY25'],
          ),
        });
      })()`,
      JSON.stringify({
        busy: false,
        definition: {
          rows: [
            "pivot-source-1:field:1",
            "pivot-source-1:field:2",
          ],
          columns: [
            "pivot-source-1:field:3",
            "pivot-source-1:field:4",
          ],
          measures: [
            {
              id: "pivot-source-1:measure:1",
              sourceFieldId: "pivot-source-1:field:5",
              caption: "Sum of Sales",
              summarizeBy: "sum",
            },
            {
              id: "pivot-source-1:measure:2",
              sourceFieldId: "pivot-source-1:field:5",
              caption: "% of Parent Row Total",
              summarizeBy: "sum",
              displayFormat: "0.00%",
              valueCalculation: { kind: "percentOfParentRowTotal" },
            },
            {
              id: "pivot-source-1:measure:3",
              sourceFieldId: "pivot-source-1:field:5",
              caption: "% of Parent Column Total",
              summarizeBy: "sum",
              displayFormat: "0.00%",
              valueCalculation: { kind: "percentOfParentColumnTotal" },
            },
          ],
        },
        rawBostonQ1: 10,
        parentRowBostonQ1: 0.5,
        parentColumnBostonQ1: 0.25,
        parentRowBostonGrand: 0.833333,
        parentColumnQ1Grand: 0.666667,
        parentRowEastFy25Group: 0.555556,
        parentColumnEastFy25Group: 0.833333,
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for % of Parent Row Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const selector = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        return JSON.stringify({
          value: selector instanceof HTMLSelectElement
            ? selector.value
            : null,
          options: selector instanceof HTMLSelectElement
            ? Array.from(selector.options)
                .map((option) => option.text)
                .join('|')
            : null,
        });
      })()`,
      JSON.stringify({
        value: "percentOfParentRowTotal",
        options: [
          "No calculation",
          "% of Grand Total",
          "% of Row Total",
          "% of Column Total",
          "% of Parent Row Total",
          "% of Parent Column Total",
          "Difference From",
          "% Difference From",
          "Running Total",
          "% Running Total",
          "Rank Smallest to Largest",
          "Rank Largest to Smallest",
        ].join("|"),
      }),
    );
    await captureFailure(view, "pivot-percent-parent-row-column-totals");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-percent-parent-row-column-totals-failure",
    );
    throw new Error(
      `Bun WebView PivotTable parent percentage test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("calculates PivotTable base-field modes in a worker and exposes shared controls", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(() => {
      const nativePostMessage = Worker.prototype.postMessage;
      window.__pivotWorkerRequests = 0;
      Worker.prototype.postMessage = function (...args) {
        window.__pivotWorkerRequests += 1;
        return nativePostMessage.apply(this, args);
      };
    })()`);

    const rows = [
      ["Region", "Sales"],
      ["East", "20"],
      ["West", "30"],
      ["North", "10"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[role="dialog"][aria-label="Create PivotTable"]',
      ))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-table-field-list"]',
      ))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:2",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        busy: false,
        values: ["Sum of Sales", "Sum of Sales2"],
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales2",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Difference From Previous",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "differenceFrom",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.value
            : null,
          item: baseItem instanceof HTMLSelectElement
            ? baseItem.value
            : null,
          items: baseItem instanceof HTMLSelectElement
            ? Array.from(baseItem.options).map((option) => option.text)
            : [],
        });
      })()`,
      JSON.stringify({
        field: "pivot-source-1:field:1",
        item: "previous",
        items: ["(previous)", "(next)", "East", "West", "North"],
      }),
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              plain(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "Difference From Previous",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "differenceFrom",
            baseFieldId: "pivot-source-1:field:1",
            baseItem: { kind: "previous" },
          },
        },
        values: {
          East: null,
          West: 10,
          North: -20,
          "Grand Total": null,
        },
      }),
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Difference From Previous",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          item: baseItem instanceof HTMLSelectElement
            ? baseItem.selectedOptions[0]?.text
            : null,
        });
      })()`,
      JSON.stringify({
        calculation: "differenceFrom",
        field: "Region",
        item: "(previous)",
      }),
    );
    await captureFailure(view, "pivot-difference-from-previous");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% Difference From Previous",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentDifferenceFrom",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          item: baseItem instanceof HTMLSelectElement
            ? baseItem.selectedOptions[0]?.text
            : null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        item: "(previous)",
        format: "123Percent",
      }),
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const rounded = (value) => {
          const number = plain(value);
          return typeof number === 'number'
            ? Math.round(number * 1_000_000) / 1_000_000
            : number;
        };
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              rounded(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "% Difference From Previous",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "percentDifferenceFrom",
            baseFieldId: "pivot-source-1:field:1",
            baseItem: { kind: "previous" },
          },
          displayFormat: "0.00%",
        },
        values: {
          East: null,
          West: 0.5,
          North: -0.666667,
          "Grand Total": null,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for % Difference From Previous",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          item: baseItem instanceof HTMLSelectElement
            ? baseItem.selectedOptions[0]?.text
            : null,
        });
      })()`,
      JSON.stringify({
        calculation: "percentDifferenceFrom",
        field: "Region",
        item: "(previous)",
      }),
    );
    await captureFailure(view, "pivot-percent-difference-from-previous");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Running Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "runningTotal",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        itemExists: false,
      }),
    );
    await view.click(
      '[data-testid="pivot-table-measure-display-format-button"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menuitemradio"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const automatic = Array.from(
        document.querySelectorAll('[role="menuitemradio"]'),
      ).find((entry) => entry.textContent?.includes('Automatic'));
      if (!(automatic instanceof HTMLButtonElement)) {
        throw new Error('Missing Automatic number format');
      }
      automatic.click();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector(
        '[data-testid="pivot-table-measure-display-format-button"]',
      )?.textContent?.trim() ?? null`,
      "123Automatic",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              plain(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "Running Total",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "runningTotal",
            baseFieldId: "pivot-source-1:field:1",
          },
        },
        values: {
          East: 20,
          West: 50,
          North: 60,
          "Grand Total": 60,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for Running Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
        });
      })()`,
      JSON.stringify({
        calculation: "runningTotal",
        field: "Region",
        itemExists: false,
      }),
    );
    await captureFailure(view, "pivot-running-total");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "% Running Total",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "percentRunningTotal",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        itemExists: false,
        format: "123Percent",
      }),
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const rounded = (value) => {
          const number = plain(value);
          return typeof number === 'number'
            ? Math.round(number * 1_000_000) / 1_000_000
            : number;
        };
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              rounded(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "% Running Total",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "percentRunningTotal",
            baseFieldId: "pivot-source-1:field:1",
          },
          displayFormat: "0.00%",
        },
        values: {
          East: 0.333333,
          West: 0.833333,
          North: 1,
          "Grand Total": 1,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for % Running Total",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        calculation: "percentRunningTotal",
        field: "Region",
        itemExists: false,
        format: "123Percent",
      }),
    );
    await captureFailure(view, "pivot-percent-running-total");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Rank Smallest to Largest",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "rankSmallestToLargest",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        itemExists: false,
      }),
    );
    await view.click(
      '[data-testid="pivot-table-measure-display-format-button"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menuitemradio"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const automatic = Array.from(
        document.querySelectorAll('[role="menuitemradio"]'),
      ).find((entry) => entry.textContent?.includes('Automatic'));
      if (!(automatic instanceof HTMLButtonElement)) {
        throw new Error('Missing Automatic number format');
      }
      automatic.click();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector(
        '[data-testid="pivot-table-measure-display-format-button"]',
      )?.textContent?.trim() ?? null`,
      "123Automatic",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              plain(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "Rank Smallest to Largest",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "rankSmallestToLargest",
            baseFieldId: "pivot-source-1:field:1",
          },
        },
        values: {
          East: 2,
          West: 3,
          North: 1,
          "Grand Total": null,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for Rank Smallest to Largest",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        calculation: "rankSmallestToLargest",
        field: "Region",
        itemExists: false,
        format: "123Automatic",
      }),
    );
    await captureFailure(view, "pivot-rank-smallest-to-largest");

    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Rank Largest to Smallest",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-show-values-as",
      "rankLargestToSmallest",
    );
    await waitForExpression(
      view,
      `(() => {
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        return JSON.stringify({
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
        });
      })()`,
      JSON.stringify({
        field: "Region",
        itemExists: false,
      }),
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : null;
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const values = Object.fromEntries(
          (result?.cells ?? [])
            .filter((cell) => (
              cell.coordinates.measureId === 'pivot-source-1:measure:2'
              && cell.coordinates.column.length === 0
            ))
            .map((cell) => [
              cell.coordinates.row.map((member) => member.value).join('/')
                || 'Grand Total',
              plain(cell.value),
            ]),
        );
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          measure: pivotTable?.definition.measures[1] ?? null,
          values,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        measure: {
          id: "pivot-source-1:measure:2",
          sourceFieldId: "pivot-source-1:field:2",
          caption: "Rank Largest to Smallest",
          summarizeBy: "sum",
          valueCalculation: {
            kind: "rankLargestToSmallest",
            baseFieldId: "pivot-source-1:field:1",
          },
        },
        values: {
          East: 2,
          West: 1,
          North: 3,
          "Grand Total": null,
        },
      }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for Rank Largest to Smallest",
    );
    await waitForExpression(
      view,
      `(() => {
        const calculation = document.querySelector(
          '[data-testid="pivot-table-show-values-as"]',
        );
        const baseField = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-field"]',
        );
        const baseItem = document.querySelector(
          '[data-testid="pivot-table-value-calculation-base-item"]',
        );
        const format = document.querySelector(
          '[data-testid="pivot-table-measure-display-format-button"]',
        );
        return JSON.stringify({
          calculation: calculation instanceof HTMLSelectElement
            ? calculation.value
            : null,
          field: baseField instanceof HTMLSelectElement
            ? baseField.selectedOptions[0]?.text
            : null,
          itemExists: baseItem !== null,
          format: format?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        calculation: "rankLargestToSmallest",
        field: "Region",
        itemExists: false,
        format: "123Automatic",
      }),
    );
    await captureFailure(view, "pivot-rank-largest-to-smallest");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-difference-from-previous-failure",
    );
    throw new Error(
      `Bun WebView PivotTable base-field calculation test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 40_000);

test("shows automatic PivotTable field subtotals in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "City", "Sales"],
      ["East", "Boston", "20"],
      ["West", "Miami", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await setSelectValueByTestId(
      view,
      "pivot-subtotal-pivot-source-1:field:1",
      "automatic",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const select = document.querySelector(
          '[data-testid="pivot-subtotal-pivot-source-1:field:1"]',
        );
        const subtotalValue = pivotTable
          ? engine.getCellData(pivotTable.sheetId, 2, 2)?.value ?? null
          : null;
        return JSON.stringify({
          end: pivotTable
            ? engine.getPivotTableResultState(pivotTable.id)?.region.range.end
              ?? null
            : null,
          label: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 2, 0)?.value ?? null
            : null,
          mode: select instanceof HTMLSelectElement ? select.value : '',
          subtotals: pivotTable?.definition.subtotals ?? [],
          value: subtotalValue && typeof subtotalValue === 'object'
            && 'value' in subtotalValue
            ? Number(subtotalValue.value)
            : subtotalValue,
        });
      })()`,
      JSON.stringify({
        end: { row: 5, col: 2 },
        label: "East Total",
        mode: "automatic",
        subtotals: [{
          fieldId: "pivot-source-1:field:1",
          mode: "automatic",
        }],
        value: 20,
      }),
    );
    await captureFailure(view, "pivot-field-subtotals");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-field-subtotals-failure",
    );
    throw new Error(
      `Bun WebView PivotTable subtotal test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("groups PivotTable dates from the field panel in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Date", "Sales"],
      ["2024-01-05", "10"],
      ["2024-03-15", "20"],
      ["2025-01-10", "30"],
      ["2025-04-02", "40"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      runtime.getSpreadsheetRuntime().engine.formatCells(
        commands.getActiveSheet().id,
        [
          { row: 1, col: 0 },
          { row: 2, col: 0 },
          { row: 3, col: 0 },
          { row: 4, col: 0 },
        ],
        { displayFormat: 'yyyy-mm-dd' },
      );
    })()`);
    await setSelection(view, 0, 0, 4, 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-date-grouping-pivot-source-1:field:1"]'))`,
      "true",
    );

    await setSelectValueByTestId(
      view,
      "pivot-date-grouping-pivot-source-1:field:1",
      "yearsQuartersMonths",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const select = document.querySelector(
          '[data-testid="pivot-date-grouping-pivot-source-1:field:1"]',
        );
        return JSON.stringify({
          grouping: pivotTable?.definition.dateGroupings ?? [],
          headers: state?.layout?.cells
            .filter((cell) => cell.role === 'rowFieldHeader')
            .map((cell) => cell.value) ?? [],
          mode: select instanceof HTMLSelectElement ? select.value : '',
          years: state?.result?.rowTree.map((year) => ({
            value: year.value,
            quarters: year.children.map((quarter) => quarter.value),
          })) ?? [],
        });
      })()`,
      JSON.stringify({
        grouping: [{
          fieldId: "pivot-source-1:field:1",
          levels: ["year", "quarter", "month"],
        }],
        headers: ["Years", "Quarters", "Months"],
        mode: "yearsQuartersMonths",
        years: [
          { value: "2024", quarters: ["Q1"] },
          { value: "2025", quarters: ["Q1", "Q2"] },
        ],
      }),
    );
    await captureFailure(view, "pivot-date-grouping");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-date-grouping-failure",
    );
    throw new Error(
      `Bun WebView PivotTable date-grouping test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("groups PivotTable numbers through the worker in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(() => {
      const nativePostMessage = Worker.prototype.postMessage;
      window.__pivotWorkerRequests = 0;
      Worker.prototype.postMessage = function (...args) {
        window.__pivotWorkerRequests += 1;
        return nativePostMessage.apply(this, args);
      };
    })()`);

    const rows = [
      ["Amount", "Sales"],
      ["-5", "10"],
      ["0", "20"],
      ["9.5", "30"],
      ["10", "40"],
      ["19.99", "50"],
      ["20", "60"],
      ["30", "70"],
      ["35", "80"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 8, 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:1",
      "rows",
    );
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-numeric-grouping-pivot-source-1:field:1"]'))`,
      "true",
    );
    await clickButtonByLabel(view, "Group numbers for Amount");
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-dialog"]',
        );
        const start = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-start"]',
        );
        const end = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-end"]',
        );
        const step = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-step"]',
        );
        return JSON.stringify({
          open: dialog !== null,
          start: start instanceof HTMLInputElement ? start.value : null,
          end: end instanceof HTMLInputElement ? end.value : null,
          step: step instanceof HTMLInputElement ? step.value : null,
          focused: document.activeElement === start,
        });
      })()`,
      JSON.stringify({
        open: true,
        start: "-5",
        end: "35",
        step: "5",
        focused: true,
      }),
    );

    await setTextInputByTestId(
      view,
      "pivot-table-numeric-grouping-start",
      "0",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-numeric-grouping-end",
      "30",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-numeric-grouping-step",
      "10",
    );
    await view.click('[data-testid="pivot-table-numeric-grouping-apply"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        const button = document.querySelector(
          '[data-testid="pivot-numeric-grouping-pivot-source-1:field:1"]',
        );
        return JSON.stringify({
          busy: model?.isComputing ?? null,
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          grouping: pivotTable?.definition.numericGroupings ?? [],
          sourceField: state?.sourceFields?.at(-1) ?? null,
          headers: state?.layout?.cells
            .filter((cell) => cell.role === 'rowFieldHeader')
            .map((cell) => cell.value) ?? [],
          groups: state?.result?.rowTree.map((group) => group.value) ?? [],
          button: button?.textContent?.trim() ?? null,
        });
      })()`,
      JSON.stringify({
        busy: false,
        workerUsed: true,
        grouping: [{
          fieldId: "pivot-source-1:field:1",
          start: { kind: "number", value: 0 },
          end: { kind: "number", value: 30 },
          step: { kind: "number", value: 10 },
        }],
        sourceField: {
          id: "pivot-source-1:field:1:numeric-group",
          kind: "text",
          name: "Amount Groups",
          sourceColumn: 0,
          numericGrouping: {
            sourceFieldId: "pivot-source-1:field:1",
            start: { kind: "number", value: 0 },
            end: { kind: "number", value: 30 },
            step: { kind: "number", value: 10 },
          },
        },
        headers: ["Amount Groups"],
        groups: ["<0", "0–<10", "10–<20", "20–30", ">30"],
        button: "0 to 30 by 10",
      }),
    );
    await clickButtonByLabel(view, "Group numbers for Amount");
    await waitForExpression(
      view,
      `(() => {
        const start = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-start"]',
        );
        const end = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-end"]',
        );
        const step = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-step"]',
        );
        const clear = document.querySelector(
          '[data-testid="pivot-table-numeric-grouping-clear"]',
        );
        return JSON.stringify({
          start: start instanceof HTMLInputElement ? start.value : null,
          end: end instanceof HTMLInputElement ? end.value : null,
          step: step instanceof HTMLInputElement ? step.value : null,
          clearEnabled: clear instanceof HTMLButtonElement
            ? !clear.disabled
            : null,
        });
      })()`,
      JSON.stringify({
        start: "0",
        end: "30",
        step: "10",
        clearEnabled: true,
      }),
    );
    await captureFailure(view, "pivot-numeric-grouping");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-numeric-grouping-failure",
    );
    throw new Error(
      `Bun WebView PivotTable numeric-grouping test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("manually groups selected PivotTable items from the grid menu in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(() => {
      const nativePostMessage = Worker.prototype.postMessage;
      window.__pivotWorkerRequests = 0;
      Worker.prototype.postMessage = function (...args) {
        window.__pivotWorkerRequests += 1;
        return nativePostMessage.apply(this, args);
      };
    })()`);

    const rows = [
      ["Region", "Sales"],
      ["East", "10"],
      ["North", "20"],
      ["South", "30"],
      ["West", "40"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 4, 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await setSelection(view, 1, 0, 2, 0);
    await rightClickCell(view, 1, 0);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="grid-context-menu-group-pivot-items"]',
      ))`,
      "true",
    );
    await view.click(
      '[data-testid="grid-context-menu-group-pivot-items"]',
    );

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        return JSON.stringify({
          workerUsed: (window.__pivotWorkerRequests ?? 0) > 0,
          grouping: pivotTable?.definition.manualGroupings ?? [],
          groups: state?.result?.rowTree.map(
            (member) => member.displayValue,
          ) ?? [],
          firstValue: state?.layout?.cells.find((cell) => (
            cell.role === 'value'
            && cell.offset.row === 1
            && cell.offset.col === 1
          ))?.value ?? null,
        });
      })()`,
      JSON.stringify({
        workerUsed: true,
        grouping: [{
          fieldId: "pivot-source-1:field:1",
          fieldName: "Region Groups",
          groups: [{
            id: "pivot-source-1:field:1:manual-group:1",
            name: "Group1",
            items: ["East", "North"],
          }],
        }],
        groups: ["Group1", "South", "West"],
        firstValue: { kind: "number", value: 30 },
      }),
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivotTable = Object.values(engine.getPivotTables())[0];
      window.__manualGroupingMemberId = pivotTable
        ? engine.getPivotTableResultState(pivotTable.id)?.result?.rowTree[0]?.id
        : null;
    })()`);
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await clickButtonByLabel(view, "Manual group settings for Region");
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-table-manual-grouping-dialog"]',
      ))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-manual-grouping-field-name",
      "Territories",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-manual-grouping-group-name-pivot-source-1:field:1:manual-group:1",
      "Atlantic",
    );
    await captureFailure(view, "pivot-manual-group-settings");
    await view.click('[data-testid="pivot-table-manual-grouping-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        return JSON.stringify({
          grouping: pivotTable?.definition.manualGroupings ?? [],
          fieldHeader: state?.layout?.cells.find((cell) => (
            cell.role === 'rowFieldHeader'
          ))?.value ?? null,
          member: state?.result?.rowTree[0]?.displayValue ?? null,
          identityStable: state?.result?.rowTree[0]?.id
            === window.__manualGroupingMemberId,
        });
      })()`,
      JSON.stringify({
        grouping: [{
          fieldId: "pivot-source-1:field:1",
          fieldName: "Territories",
          groups: [{
            id: "pivot-source-1:field:1:manual-group:1",
            name: "Atlantic",
            items: ["East", "North"],
          }],
        }],
        fieldHeader: "Territories",
        member: "Atlantic",
        identityStable: true,
      }),
    );

    await setSelection(view, 1, 0, 1, 0);
    await rightClickCell(view, 1, 0);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="grid-context-menu-ungroup-pivot-items"]',
      ))`,
      "true",
    );
    await captureFailure(view, "pivot-manual-item-grouping");
    await view.click(
      '[data-testid="grid-context-menu-ungroup-pivot-items"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        return JSON.stringify({
          grouping: pivotTable?.definition.manualGroupings ?? [],
          groups: state?.result?.rowTree.map(
            (member) => member.displayValue,
          ) ?? [],
        });
      })()`,
      JSON.stringify({
        grouping: [],
        groups: ["East", "North", "South", "West"],
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-manual-item-grouping-failure",
    );
    throw new Error(
      `Bun WebView PivotTable manual-grouping test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("shows PivotTable source details from the grid menu in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Sales"],
      ["East", "10"],
      ["West", "20"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await setSelection(view, 3, 1, 3, 1);
    await rightClickCell(view, 3, 1);
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="grid-context-menu-show-pivot-details"]',
      ))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-show-pivot-details"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const activeSheetId = binding.getSpreadsheetSessionRuntimeBinding()
          .session.getState().activeSheetId;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const plain = (value) => value && typeof value === 'object'
          && 'value' in value
          ? Number(value.value)
          : value ?? null;
        const cell = (row, col) => plain(
          engine.getCellData(activeSheetId, row, col)?.value ?? null,
        );
        return JSON.stringify({
          onNewSheet: activeSheetId !== pivotTable?.sheetId,
          sheetCount: engine.getState().sheetOrder.length,
          headers: [cell(0, 0), cell(0, 1)],
          firstRecord: [cell(1, 0), cell(1, 1)],
          secondRecord: [cell(2, 0), cell(2, 1)],
          headerBold: engine.getCellData(activeSheetId, 0, 0)?.format?.bold
            ?? false,
        });
      })()`,
      JSON.stringify({
        onNewSheet: true,
        sheetCount: 3,
        headers: ["Region", "Sales"],
        firstRecord: ["East", 10],
        secondRecord: ["West", 20],
        headerBold: true,
      }),
    );
    await captureFailure(view, "pivot-show-details");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-show-details-failure",
    );
    throw new Error(
      `Bun WebView PivotTable Show Details test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("shows filtered-out PivotTable items as blank rows in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Channel", "Sales"],
      ["East", "Online", "10"],
      ["West", "Retail", "20"],
      ["North", "Online", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, rows.length - 1, rows[0]!.length - 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await view.evaluate(`(async () => {
      const binding = await import(
        '/src/store/spreadsheet-session-runtime-binding.ts'
      );
      const session = binding.getSpreadsheetSessionRuntimeBinding().session;
      const model = session.pivotTables.getFieldListReadModel();
      const channel = model?.areas.rows.find(
        (item) => item.fieldId === 'pivot-source-1:field:2',
      );
      if (!channel) throw new Error('Missing Channel row field');
      const moved = session.pivotTables.dispatchFieldCommand({
        kind: 'movePivotTableField',
        pivotTableId: model.pivotTableId,
        itemId: channel.id,
        fromArea: 'rows',
        toArea: 'filters',
      });
      if (!moved.ok) throw new Error('Could not move Channel to Filters');
      const nextModel = session.pivotTables.getFieldListReadModel();
      const channelFilter = nextModel?.areas.filters[0]?.filter;
      const online = channelFilter?.members.find(
        (member) => member.label === 'Online',
      );
      if (!channelFilter || !online) {
        throw new Error('Missing Online Channel filter item');
      }
      const filtered = session.pivotTables.dispatchFieldCommand({
        ...channelFilter.applyCommand,
        selectedMemberKeys: [online.key],
      });
      if (!filtered.ok) throw new Error('Could not filter Channel to Online');
    })()`);
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:field:1"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector(
        '[data-testid="pivot-show-items-with-no-data-pivot-source-1:field:1"]',
      ))`,
      "true",
    );

    await clickCheckboxByTestId(
      view,
      "pivot-show-items-with-no-data-pivot-source-1:field:1",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const plain = (value) => (
          value && typeof value === 'object' && 'value' in value
            ? Number(value.value)
            : value ?? null
        );
        const westCell = state?.result?.cells.find((cell) => (
          cell.role === 'value'
          && cell.coordinates.row.at(-1)?.value === 'West'
        ));
        const checkbox = document.querySelector(
          '[data-testid="pivot-show-items-with-no-data-pivot-source-1:field:1"]',
        );
        return JSON.stringify({
          checked: checkbox instanceof HTMLInputElement
            ? checkbox.checked
            : false,
          showItemsWithNoDataFieldIds:
            pivotTable?.definition.showItemsWithNoDataFieldIds ?? [],
          end: state?.region.range.end ?? null,
          rows: pivotTable ? [1, 2, 3, 4].map((row) => ({
            label: plain(engine.getCellData(pivotTable.sheetId, row, 0)?.value),
            value: plain(engine.getCellData(pivotTable.sheetId, row, 1)?.value),
          })) : [],
          west: westCell ? {
            value: plain(westCell.value),
            sourceRecordCount: westCell.sourceRecordCount,
            coordinates: westCell.coordinates.row.map(
              (member) => member.value,
            ),
          } : null,
        });
      })()`,
      JSON.stringify({
        checked: true,
        showItemsWithNoDataFieldIds: ["pivot-source-1:field:1"],
        end: { row: 4, col: 1 },
        rows: [
          { label: "East", value: 10 },
          { label: "West", value: null },
          { label: "North", value: 30 },
          { label: "Grand Total", value: 40 },
        ],
        west: {
          value: null,
          sourceRecordCount: 0,
          coordinates: ["West"],
        },
      }),
    );
    await captureFailure(view, "pivot-show-items-with-no-data");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-show-items-with-no-data-failure",
    );
    throw new Error(
      `Bun WebView PivotTable show-items-with-no-data test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("formats a PivotTable measure through Value Field Settings in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-value-field-settings-dialog"]'))`,
      "true",
    );
    await view.click(
      '[data-testid="pivot-table-measure-display-format-button"]',
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menu"][aria-label="Number format options"]'))`,
      "true",
    );
    await captureFailure(view, "pivot-measure-number-format-picker");

    await view.evaluate(`(() => {
      const menu = document.querySelector(
        '[role="menu"][aria-label="Number format options"]',
      );
      const button = Array.from(menu?.querySelectorAll("button") ?? []).find(
        (candidate) => candidate.querySelector(
          "span.min-w-0",
        )?.textContent?.trim() === "Currency",
      );
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error("Missing Currency number-format option");
      }
      button.click();
    })()`);
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const measure = pivotTable?.definition.measures.find(
          (candidate) => candidate.sourceFieldId === "pivot-source-1:field:3",
        );
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        const valueCells = state?.layout?.cells.filter(
          (cell) => cell.measureId === measure?.id
            && (
              cell.role === "value"
              || cell.role === "columnGrandTotal"
              || cell.role === "rowGrandTotal"
              || cell.role === "grandTotal"
              || cell.role === "subtotal"
            ),
        ) ?? [];
        const formats = pivotTable
          ? valueCells.map((cell) => engine.getCellData(
              pivotTable.sheetId,
              pivotTable.anchor.row + cell.offset.row,
              pivotTable.anchor.col + cell.offset.col,
            )?.format?.displayFormat ?? null)
          : [];
        return JSON.stringify({
          dialogOpen: !!document.querySelector(
            '[data-testid="pivot-table-value-field-settings-dialog"]',
          ),
          displayFormat: measure?.displayFormat ?? null,
          formattedValueCells: formats.length,
          everyValueCellFormatted:
            formats.length > 0 && formats.every(
              (format) => format === measure?.displayFormat,
            ),
        });
      })()`,
      JSON.stringify({
        dialogOpen: false,
        displayFormat: "$#,##0.00",
        formattedValueCells: 3,
        everyValueCellFormatted: true,
      }),
    );
    await captureFailure(view, "pivot-measure-number-format-applied");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-measure-number-format-failure",
    );
    throw new Error(
      `Bun WebView PivotTable measure number-format test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("applies PivotTable style presets and banding in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 960,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Quarter", "Units", "Sales"],
      ["East", "Q1", "2", "20"],
      ["East", "Q2", "4", "40"],
      ["North", "Q1", "3", "30"],
      ["South", "Q1", "5", "50"],
      ["West", "Q2", "6", "60"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, rows.length - 1, rows[0]!.length - 1);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-style"]'))`,
      "true",
    );

    await view.click('[data-testid="pivot-layout-style-toggle"]');
    await view.click('[data-testid="pivot-style-preset-mediumGreen"]');
    await view.click('[data-testid="pivot-style-option-bandedColumns"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import(
          '/src/store/spreadsheet-session-runtime-binding.ts'
        );
        const engine = runtime.getSpreadsheetRuntime().engine;
        const session = binding.getSpreadsheetSessionRuntimeBinding().session;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const headerStyle = session.grid.getCellReadModel(0, 2)
          .pivotTableStyle;
        const bodyStyle = session.grid.getCellReadModel(1, 2)
          .pivotTableStyle;
        return JSON.stringify({
          style: pivotTable?.definition.style ?? null,
          headerStyle: headerStyle
            ? {
                styleId: headerStyle.styleId,
                role: headerStyle.role,
                bodyRowIndex: headerStyle.bodyRowIndex,
              }
            : null,
          bodyStyle: bodyStyle
            ? {
                role: bodyStyle.role,
                bodyRowIndex: bodyStyle.bodyRowIndex,
                dataColumnIndex: bodyStyle.dataColumnIndex,
                bandedRows: bodyStyle.bandedRows,
                bandedColumns: bodyStyle.bandedColumns,
              }
            : null,
          mediumSelected: document.querySelector(
            '[data-testid="pivot-style-preset-mediumGreen"]',
          )?.getAttribute("aria-checked"),
          bandedColumnsChecked: (
            document.querySelector(
              '[data-testid="pivot-style-option-bandedColumns"]',
            )
          )?.checked,
        });
      })()`,
      JSON.stringify({
        style: {
          styleId: "mediumGreen",
          showRowHeaders: true,
          showColumnHeaders: true,
          bandedRows: true,
          bandedColumns: true,
        },
        headerStyle: {
          styleId: "mediumGreen",
          role: "measureHeader",
          bodyRowIndex: -1,
        },
        bodyStyle: {
          role: "value",
          bodyRowIndex: 0,
          dataColumnIndex: 0,
          bandedRows: true,
          bandedColumns: true,
        },
        mediumSelected: "true",
        bandedColumnsChecked: true,
      }),
    );
    await captureFailure(view, "pivot-table-style-banding");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-table-style-banding-failure",
    );
    throw new Error(
      `Bun WebView PivotTable style test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("copies displayed PivotTable results as ordinary values in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivotTable = Object.values(engine.getPivotTables())[0];
      if (!pivotTable) throw new Error('Missing PivotTable');
      const updated = engine.updatePivotTableDefinition(pivotTable.id, {
        ...pivotTable.definition,
        measures: pivotTable.definition.measures.map((measure, index) =>
          index === 1
            ? { ...measure, displayFormat: '0.00' }
            : measure
        ),
      });
      if (!updated.ok) throw new Error('Failed to format PivotTable measure');
    })()`);
    await setSelection(view, 0, 0, 3, 2);
    await waitForGridKeyboardClipboardReady(view);

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      const data = {};
      const event = new Event('copy', { bubbles: true, cancelable: true });
      Object.defineProperty(event, 'clipboardData', {
        value: {
          getData: (type) => data[type] ?? '',
          setData: (type, value) => {
            data[type] = value;
          },
        },
      });
      grid.focus();
      grid.dispatchEvent(event);
      window.__pivotClipboardData = data;
    })()`);

    const expectedText = [
      "Region\tSum of Units\tSum of Sales",
      "East\t2\t20.00",
      "West\t3\t30.00",
      "Grand Total\t5\t50.00",
    ].join("\n");
    await waitForExpression(
      view,
      `(() => {
        const data = window.__pivotClipboardData ?? {};
        const payload = JSON.parse(
          data['application/x-msheet'] ?? 'null',
        );
        const valueCell = payload?.clipboard?.cells?.['1,2'];
        return JSON.stringify({
          text: data['text/plain'] ?? null,
          mode: payload?.clipboardMode ?? null,
          input: valueCell?.input ?? null,
          valueText: valueCell?.valueText ?? null,
          source: valueCell?.materializedValue?.source ?? null,
        });
      })()`,
      JSON.stringify({
        text: expectedText,
        mode: "copy",
        input: "20",
        valueText: "20",
        source: {
          kind: "number",
          fractionDigits: 0,
          isPercent: false,
        },
      }),
    );

    await setSelection(view, 0, 5, 0, 5);
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      const data = window.__pivotClipboardData ?? {};
      const event = new Event('paste', { bubbles: true, cancelable: true });
      Object.defineProperty(event, 'clipboardData', {
        value: {
          getData: (type) => data[type] ?? '',
          setData: () => {},
        },
      });
      grid.focus();
      grid.dispatchEvent(event);
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        if (!pivotTable) return 'missing';
        const header = engine.getCellData(pivotTable.sheetId, 0, 5);
        const value = engine.getCellData(pivotTable.sheetId, 1, 7);
        return JSON.stringify({
          headerInput: header?.input ?? null,
          headerValue: header?.value ?? null,
          valueInput: value?.input ?? null,
          valueDisplayFormat: value?.format?.displayFormat ?? null,
          isGenerated: !!engine.getPivotGeneratedCell(
            pivotTable.sheetId,
            1,
            7,
          ),
        });
      })()`,
      JSON.stringify({
        headerInput: "Region",
        headerValue: "Region",
        valueInput: "20",
        valueDisplayFormat: "0.00",
        isGenerated: false,
      }),
    );
    await captureFailure(view, "pivot-copy-as-values");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-copy-as-values-failure",
    );
    throw new Error(
      `Bun WebView PivotTable copy-as-values test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("keeps PivotTable field-menu keyboard focus contained and restores its trigger", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-header-anchor-0-0"]'))`,
      "true",
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(!!document.activeElement?.closest('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const cancel = document.querySelector(
        '[data-testid="pivot-table-grid-filter-cancel"]',
      );
      if (!(cancel instanceof HTMLButtonElement)) {
        throw new Error('Missing PivotTable field-menu cancel button');
      }
      cancel.focus();
    })()`);
    await pressKey(view, "Tab");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "pivot-table-grid-sort-ascending",
    );
    await view.evaluate(`(() => {
      const target = document.activeElement;
      if (!(target instanceof HTMLElement)) {
        throw new Error('Missing active PivotTable field-menu control');
      }
      target.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'Tab',
        code: 'Tab',
        shiftKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "pivot-table-grid-filter-cancel",
    );
    await captureFailure(view, "pivot-m3-review-keyboard-focus");

    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `JSON.stringify({
        menu: !!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'),
        focus: document.activeElement?.getAttribute('data-testid') ?? '',
        headerId: document.querySelector(
          '[data-testid="pivot-table-field-header-anchor-0-0"]',
        )?.id ?? '',
      })`,
      JSON.stringify({
        menu: false,
        focus: "pivot-table-field-header-anchor-0-0",
        headerId: "pivot-table-field-header-0-0",
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-field-menu-keyboard-failure",
    );
    throw new Error(
      `Bun WebView PivotTable field-menu keyboard test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 30_000);

test("creates a PivotTable and exposes its field list in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const rows = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    const replacementRows = [
      ["Sales", "Region", "Units"],
      ["50", "East", "5"],
      ["90", "West", "9"],
    ];
    for (let row = 0; row < replacementRows.length; row += 1) {
      for (let col = 0; col < replacementRows[row]!.length; col += 1) {
        await setCellInputFromStore(
          view,
          row,
          col + 4,
          replacementRows[row]![col]!,
        );
      }
    }
    await setSelection(view, 0, 0, 2, 2);

    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-source"]')?.textContent?.trim() ?? ''`,
      "=Sheet1!$A$1:$C$3",
    );

    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const targets = Array.from(
          document.querySelectorAll(
            '[data-testid^="pivot-actions-"], [data-testid^="pivot-configure-"]',
          ),
        );
        return String(
          targets.length > 0
            && targets.every((target) => {
              const rect = target.getBoundingClientRect();
              return rect.width >= 24 && rect.height >= 24;
            }),
        );
      })()`,
      "true",
    );
    await waitForExpression(
      view,
      `JSON.stringify({
        overlay: !!document.querySelector('[data-testid="pivot-table-grid-overlay"]'),
        outline: document.querySelectorAll('[data-testid="pivot-table-outline-frame"]').length,
        header: !!document.querySelector('[data-testid="pivot-table-field-header-anchor-0-0"]'),
      })`,
      JSON.stringify({ overlay: true, outline: 1, header: true }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-field-list"]')?.textContent?.includes('Sum of Sales') ? 'true' : 'false'`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        return String(getCellData(sheet.id, 0, 0)?.value ?? '');
      })()`,
      "Region",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 1, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "20",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1",
    );

    await setSelectValueByTestId(
      view,
      "pivot-grand-total-mode",
      "off",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        return JSON.stringify({
          end: state?.region.range.end ?? null,
          mode: pivotTable?.definition.grandTotalMode ?? '',
          total: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 3, 0)?.value ?? null
            : null,
        });
      })()`,
      JSON.stringify({
        end: { row: 2, col: 2 },
        mode: "off",
        total: null,
      }),
    );
    await setSelectValueByTestId(
      view,
      "pivot-grand-total-mode",
      "rowsAndColumns",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : null;
        return JSON.stringify({
          end: state?.region.range.end ?? null,
          mode: pivotTable?.definition.grandTotalMode ?? '',
          total: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 3, 0)?.value ?? null
            : null,
        });
      })()`,
      JSON.stringify({
        end: { row: 3, col: 2 },
        mode: "rowsAndColumns",
        total: "Grand Total",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-table-grid-sort-descending"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const sheet = engine.getState().sheets[pivotTable?.sheetId ?? ''];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          firstMember: sheet && pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
          sort: pivotTable?.definition.sort ?? [],
          selected: model?.areas.rows[0]?.sortOptionId ?? '',
        });
      })()`,
      JSON.stringify({
        firstMember: "West",
        sort: [{
          fieldId: "pivot-source-1:field:1",
          direction: "descending",
          by: { kind: "label" },
        }],
        selected: "label:descending",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-grid-label-filter",
      "beginsWith",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-label-filter-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-label-filter-value",
      "E",
    );
    await view.click('[data-testid="pivot-table-label-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          active: model?.areas.rows[0]?.labelFilter?.isActive ?? false,
          dialog: !!document.querySelector(
            '[data-testid="pivot-table-label-filter-dialog"]',
          ),
          filters: pivotTable?.definition.filters ?? [],
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
          gridFilters: model?.areas.filters.length ?? -1,
        });
      })()`,
      JSON.stringify({
        active: true,
        dialog: false,
        filters: [{
          id: "pivot-table-1:filter:1",
          kind: "label",
          fieldId: "pivot-source-1:field:1",
          operator: "beginsWith",
          value: "E",
        }],
        firstMember: "East",
        gridFilters: 0,
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-grid-label-filter-summary"]')?.textContent?.trim() ?? ''`,
      "Label: Begins with “E”",
    );
    await view.click(
      '[data-testid="pivot-table-grid-clear-field-filter"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filters: pivotTable?.definition.filters ?? [],
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
        });
      })()`,
      JSON.stringify({
        active: "false",
        filters: [],
        firstMember: "West",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-grid-value-filter",
      "value:greaterThan",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-value-filter-dialog"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-value-filter-measure",
      "pivot-source-1:measure:2",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-value-filter-value",
      "20",
    );
    await view.click('[data-testid="pivot-table-value-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        const filter = pivotTable?.definition.filters.find(
          (candidate) => candidate.kind === 'value',
        );
        return JSON.stringify({
          active: model?.areas.rows[0]?.valueFilter?.isActive ?? false,
          dialog: !!document.querySelector(
            '[data-testid="pivot-table-value-filter-dialog"]',
          ),
          filter: filter ? {
            fieldId: filter.fieldId,
            kind: filter.kind,
            measureId: filter.measureId,
            operator: filter.operator,
          } : null,
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
          value: model?.areas.rows[0]?.valueFilter?.value ?? '',
        });
      })()`,
      JSON.stringify({
        active: true,
        dialog: false,
        filter: {
          fieldId: "pivot-source-1:field:1",
          kind: "value",
          measureId: "pivot-source-1:measure:2",
          operator: "greaterThan",
        },
        firstMember: "West",
        value: "20",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-grid-value-filter-summary"]')?.textContent?.trim() ?? ''`,
      "Value: Sum of Sales · Greater than 20",
    );
    await captureFailure(view, "pivot-m3-review-active-filter-summary");
    await view.click(
      '[data-testid="pivot-table-grid-clear-field-filter"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filters: pivotTable?.definition.filters ?? [],
        });
      })()`,
      JSON.stringify({
        active: "false",
        filters: [],
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-field-menu"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-grid-value-filter",
      "rank:bottom",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-rank-filter-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-rank-filter-count",
      "1",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-rank-filter-measure",
      "pivot-source-1:measure:2",
    );
    await view.click('[data-testid="pivot-table-rank-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        const filter = pivotTable?.definition.filters.find(
          (candidate) => candidate.kind === 'rank',
        );
        return JSON.stringify({
          active: model?.areas.rows[0]?.rankFilter?.isActive ?? false,
          dialog: !!document.querySelector(
            '[data-testid="pivot-table-rank-filter-dialog"]',
          ),
          filter: filter ? {
            count: filter.count,
            direction: filter.direction,
            fieldId: filter.fieldId,
            kind: filter.kind,
            measureId: filter.measureId,
          } : null,
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
        });
      })()`,
      JSON.stringify({
        active: true,
        dialog: false,
        filter: {
          count: 1,
          direction: "bottom",
          fieldId: "pivot-source-1:field:1",
          kind: "rank",
          measureId: "pivot-source-1:measure:2",
        },
        firstMember: "East",
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-grid-rank-filter-summary"]')?.textContent?.trim() ?? ''`,
      "Rank: Bottom 1 items · Sum of Sales",
    );
    await view.click(
      '[data-testid="pivot-table-grid-clear-field-filter"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filters: pivotTable?.definition.filters ?? [],
        });
      })()`,
      JSON.stringify({
        active: "false",
        filters: [],
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-grid-filter-search"]'))`,
      "true",
    );
    await view.click(
      '[data-testid="pivot-table-grid-filter-member-0"] input[type="checkbox"]',
    );
    await view.click('[data-testid="pivot-table-grid-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const filters = pivotTable?.definition.filters ?? [];
        const areas = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas;
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filter: filters[0] ?? null,
          firstMember: pivotTable
            ? engine.getCellData(pivotTable.sheetId, 1, 0)?.value ?? null
            : null,
          reportFilters: areas?.filters.length ?? -1,
        });
      })()`,
      JSON.stringify({
        active: "true",
        filter: {
          id: "pivot-table-1:filter:1",
          kind: "axisItems",
          fieldId: "pivot-source-1:field:1",
          mode: "include",
          items: ["West"],
        },
        firstMember: "West",
        reportFilters: 0,
      }),
    );

    await view.click('[data-testid="pivot-table-field-header-anchor-0-0"]');
    await view.click(
      '[data-testid="pivot-table-grid-clear-field-filter"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        return JSON.stringify({
          active: document.querySelector(
            '[data-testid="pivot-table-field-header-anchor-0-0"]',
          )?.getAttribute('data-filter-active') ?? '',
          filters: pivotTable?.definition.filters ?? [],
        });
      })()`,
      JSON.stringify({ active: "false", filters: [] }),
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:1",
      "columns",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const areas = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas;
        return JSON.stringify({
          rows: areas?.rows.map((item) => item.label) ?? [],
          columns: areas?.columns.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({ rows: [], columns: ["Region"] }),
    );

    await view.click(
      '[data-testid="pivot-actions-pivot-source-1:measure:2"]',
    );
    await waitForExpression(
      view,
      `(() => {
        const trigger = document.querySelector(
          '[data-testid="pivot-actions-pivot-source-1:measure:2"]',
        );
        const settings = document.querySelector(
          '[data-testid="pivot-caption-pivot-source-1:measure:2"]',
        );
        return JSON.stringify({
          expanded: trigger?.getAttribute('aria-expanded') ?? '',
          focused: document.activeElement === settings,
          menu: !!document.querySelector(
            '[data-testid="pivot-field-actions-menu-pivot-source-1:measure:2"]',
          ),
        });
      })()`,
      JSON.stringify({ expanded: "true", focused: true, menu: true }),
    );
    await clickButtonByLabel(
      view,
      "Value Field Settings for Sum of Sales",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-value-field-settings-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-measure-caption-input",
      "Net Sales",
    );
    await view.click('[data-testid="pivot-table-measure-caption-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const measure = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.values.find((item) => item.id === 'pivot-source-1:measure:2');
        return JSON.stringify({
          label: measure?.label ?? '',
          dialog: !!document.querySelector('[data-testid="pivot-table-value-field-settings-dialog"]'),
        });
      })()`,
      JSON.stringify({ label: "Net Sales", dialog: false }),
    );

    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:measure:2"]',
    );
    await setSelectValueByTestId(
      view,
      "pivot-aggregation-pivot-source-1:measure:2",
      "average",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const measure = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.values.find((item) => item.id === 'pivot-source-1:measure:2');
        return JSON.stringify({
          label: measure?.label ?? '',
          aggregation: measure?.aggregation ?? '',
        });
      })()`,
      JSON.stringify({ label: "Net Sales", aggregation: "average" }),
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-field-pivot-source-1:field:1",
      "filters",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        return binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.filters.map((item) => item.label).join(',') ?? '';
      })()`,
      "Region",
    );

    await view.click('[data-testid^="pivot-table-filter-anchor-"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-filter-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        return JSON.stringify(binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getActiveGridFilterMenuTarget());
      })()`,
      JSON.stringify({
        fieldId: "pivot-source-1:field:1",
        filterId: "pivot-table-1:filter:1",
        pivotTableId: "pivot-table-1",
      }),
    );
    await view.click(
      '[data-testid="pivot-table-filter-member-1"] input[type="checkbox"]',
    );
    await view.click('[data-testid="pivot-table-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const filter = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.filters[0]?.filter;
        return JSON.stringify({
          active: filter?.isActive ?? false,
          selected: filter?.selectedMemberKeys.length ?? 0,
        });
      })()`,
      JSON.stringify({ active: true, selected: 1 }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid^="pivot-table-filter-anchor-"]')
        ?.getAttribute('data-filter-active') ?? ''`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "20",
    );
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector(
          '[data-testid="pivot-actions-pivot-table-1:filter:1"]',
        );
        return button?.getAttribute('data-filter-active') ?? '';
      })()`,
      "true",
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const sourceSheetId = runtime.getSpreadsheetRuntime()
        .engine.getState().sheetOrder[0];
      runtime.getSpreadsheetRuntime()
        .engine.setCellInput(sourceSheetId, 1, 2, '40');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "20",
    );

    await view.click('[data-testid="pivot-table-command-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-command-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-table-refresh"]');
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "40",
    );

    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-auto-refresh"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return Object.values(runtime.getSpreadsheetRuntime().engine.getPivotSources())[0]
          ?.refreshPolicy ?? '';
      })()`,
      "onSourceChange",
    );
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sourceSheetId = engine.getState().sheetOrder[0];
      engine.setCellInput(sourceSheetId, 1, 2, '45');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "45",
    );
    await view.click('[data-testid="pivot-table-command-trigger"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="pivot-table-auto-refresh"]')
        ?.getAttribute('aria-checked') ?? ''`,
      "true",
    );
    await captureFailure(view, "pivot-source-auto-refresh");
    await view.click('[data-testid="pivot-table-auto-refresh"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return Object.values(runtime.getSpreadsheetRuntime().engine.getPivotSources())[0]
          ?.refreshPolicy ?? '';
      })()`,
      "manual",
    );
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sourceSheetId = engine.getState().sheetOrder[0];
      engine.setCellInput(sourceSheetId, 1, 2, '42');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "45",
    );
    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-refresh-all"]');
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "42",
    );

    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-change-source"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="change-pivot-table-source-dialog"]'))`,
      "true",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-source-range",
      "E1:G3",
    );
    await view.click('[data-testid="change-pivot-table-source-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const source = Object.values(engine.getPivotSources())[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          label: model?.sourceLabel ?? '',
          range: source?.kind === 'range' ? source.range : null,
          revision: source?.revision ?? null,
          fieldIds: source?.kind === 'range' ? source.fieldIds : [],
          dialog: !!document.querySelector('[data-testid="change-pivot-table-source-dialog"]'),
        });
      })()`,
      JSON.stringify({
        label: "=Sheet1!$E$1:$G$3",
        range: {
          start: { row: 0, col: 4 },
          end: { row: 2, col: 6 },
        },
        revision: 5,
        fieldIds: [
          "pivot-source-1:field:3",
          "pivot-source-1:field:1",
          "pivot-source-1:field:2",
        ],
        dialog: false,
      }),
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 2, 2)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "50",
    );

    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-move"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="move-pivot-table-dialog"]'))`,
      "true",
    );
    await setSelectValueByTestId(
      view,
      "pivot-table-destination-sheet",
      "sheet_1",
    );
    await setTextInputByTestId(
      view,
      "pivot-table-destination-anchor",
      "E6",
    );
    await view.click('[data-testid="move-pivot-table-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const sheet = getActiveSheet();
        return JSON.stringify({
          activeSheet: sheet.name,
          anchor: pivotTable?.anchor ?? null,
          sheetId: pivotTable?.sheetId ?? null,
          generated: !!engine.getPivotGeneratedCell(sheet.id, 5, 4),
          dialog: !!document.querySelector('[data-testid="move-pivot-table-dialog"]'),
        });
      })()`,
      JSON.stringify({
        activeSheet: "Sheet1",
        anchor: { col: 4, row: 5 },
        sheetId: "sheet_1",
        generated: true,
        dialog: false,
      }),
    );

    await view.evaluate(`window.confirm = () => true`);
    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-delete"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        return JSON.stringify({
          panel: !!document.querySelector('[data-testid="pivot-table-field-list"]'),
          pivotTables: Object.keys(engine.getPivotTables()).length,
          sources: Object.keys(engine.getPivotSources()).length,
        });
      })()`,
      JSON.stringify({ panel: false, pivotTables: 0, sources: 0 }),
    );

    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      binding.getSpreadsheetSessionRuntimeBinding().session.undo();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
        const value = getCellData(sheet.id, 7, 6)?.value;
        return value && typeof value === 'object' && 'value' in value
          ? String(value.value)
          : String(value ?? '');
      })()`,
      "50",
    );

    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      binding.getSpreadsheetSessionRuntimeBinding().session.redo();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "false",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-pivot-table-failure");
    throw new Error(
      `Bun WebView PivotTable test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 35_000);

test("completes the PivotTable M2 acceptance scenario across reload", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      runtime.getSpreadsheetRuntime().engine.setSettings({
        dateOrderPreference: 'ymd',
      });
    })()`);

    const rows = [
      ["Date", "Region", "Product", "Units", "Sales", "Raw Date"],
      ["=F2", "East", "A", "2", "20", "2026-01-01"],
      ["=F3", "East", "B", "4", "40", "2026-01-02"],
      ["=F4", "West", "A", "6", "60", "2026-01-03"],
      ["=F5", "West", "B", "8", "80", "2026-01-04"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sourceSheetId = engine.getState().sheetOrder[0];
      engine.formatCells(sourceSheetId, [
        { row: 1, col: 0 },
        { row: 2, col: 0 },
        { row: 3, col: 0 },
        { row: 4, col: 0 },
      ], { displayFormat: 'yyyy-mm-dd' });
    })()`);
    await setSelection(view, 0, 0, 4, 4);

    await clickButtonByLabel(view, "Insert PivotTable");
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sourceSheetId = engine.getState().sheetOrder[0];
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel();
        return JSON.stringify({
          calculatedSource: engine.getCellData(sourceSheetId, 1, 0)?.source?.kind
            ?? null,
          fields: model?.fields.map((field) => ({
            name: field.name,
            kind: field.kind,
          })) ?? [],
          rows: model?.areas.rows.map((item) => item.label) ?? [],
          values: model?.areas.values.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({
        calculatedSource: "formula",
        fields: [
          { name: "Date", kind: "date" },
          { name: "Region", kind: "text" },
          { name: "Product", kind: "text" },
          { name: "Units", kind: "number" },
          { name: "Sales", kind: "number" },
        ],
        rows: ["Date", "Region", "Product"],
        values: ["Sum of Units", "Sum of Sales"],
      }),
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : undefined;
        const label = state?.layout?.cells.find(
          (cell) => cell.role === 'grandTotalLabel',
        )?.value;
        const firstDateMember = state?.layout?.cells.find(
          (cell) => cell.fieldId === 'pivot-source-1:field:1'
            && cell.role === 'rowMember',
        );
        return JSON.stringify({
          grandTotal: label ?? null,
          dateSource: firstDateMember?.source ?? null,
        });
      })()`,
      JSON.stringify({
        grandTotal: "Grand Total",
        dateSource: { kind: "temporal", temporalKind: "date" },
      }),
    );

    await clickButtonByLabel(view, "Remove Sum of Units");
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        return JSON.stringify(binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.values.map((item) => item.label) ?? []);
      })()`,
      JSON.stringify(["Sum of Sales"]),
    );
    await setSelectValueByTestId(
      view,
      "pivot-add-pivot-source-1:field:4",
      "values",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        return JSON.stringify(binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.values.map((item) => item.label) ?? []);
      })()`,
      JSON.stringify(["Sum of Sales", "Sum of Units"]),
    );
    await view.click(
      '[data-testid="pivot-configure-pivot-source-1:measure:2"]',
    );
    await setSelectValueByTestId(
      view,
      "pivot-aggregation-pivot-source-1:measure:2",
      "average",
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:3",
      "columns",
      0,
    );
    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:1",
      "filters",
      0,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const areas = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas;
        return JSON.stringify({
          filters: areas?.filters.map((item) => item.label) ?? [],
          columns: areas?.columns.map((item) => item.label) ?? [],
          rows: areas?.rows.map((item) => item.label) ?? [],
          values: areas?.values.map((item) => ({
            label: item.label,
            aggregation: item.aggregation,
          })) ?? [],
        });
      })()`,
      JSON.stringify({
        filters: ["Date"],
        columns: ["Product"],
        rows: ["Region"],
        values: [
          { label: "Average of Sales", aggregation: "average" },
          { label: "Sum of Units", aggregation: "sum" },
        ],
      }),
    );

    await view.click('[data-testid^="pivot-table-filter-anchor-"]');
    await waitForExpression(
      view,
      `JSON.stringify(Array.from(
        document.querySelectorAll('[data-testid^="pivot-table-filter-member-"] label'),
      ).map((label) => label.textContent?.trim() ?? ''))`,
      JSON.stringify([
        "2026-01-01",
        "2026-01-02",
        "2026-01-03",
        "2026-01-04",
      ]),
    );
    await view.click(
      '[data-testid="pivot-table-filter-member-2"] input[type="checkbox"]',
    );
    await view.click(
      '[data-testid="pivot-table-filter-member-3"] input[type="checkbox"]',
    );
    await view.click('[data-testid="pivot-table-filter-apply"]');
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const filter = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()
          ?.areas.filters[0]?.filter;
        return JSON.stringify({
          active: filter?.isActive ?? false,
          selected: filter?.selectedMemberKeys.length ?? 0,
        });
      })()`,
      JSON.stringify({ active: true, selected: 2 }),
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sourceSheetId = engine.getState().sheetOrder[0];
      engine.setCellInput(sourceSheetId, 1, 4, '100');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : undefined;
        const values = result?.cells
          .filter((cell) => cell.role === 'value'
            && cell.coordinates.measureId === 'pivot-source-1:measure:2')
          .map((cell) => Number(cell.value?.value ?? cell.value))
          .filter(Number.isFinite)
          .sort((left, right) => left - right) ?? [];
        return JSON.stringify(values);
      })()`,
      JSON.stringify([20, 40]),
    );
    await view.click('[data-testid="pivot-table-command-trigger"]');
    await view.click('[data-testid="pivot-table-refresh"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const result = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)?.result
          : undefined;
        const values = result?.cells
          .filter((cell) => cell.role === 'value'
            && cell.coordinates.measureId === 'pivot-source-1:measure:2')
          .map((cell) => Number(cell.value?.value ?? cell.value))
          .filter(Number.isFinite)
          .sort((left, right) => left - right) ?? [];
        return JSON.stringify(values);
      })()`,
      JSON.stringify([40, 100]),
    );

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : undefined;
        const generatedCell = state?.layout?.cells.find(
          (cell) => cell.role === 'value'
            && cell.measureId === 'pivot-source-1:measure:2'
            && cell.value !== null,
        );
        if (!pivotTable || !state?.region || !generatedCell) return '';

        const generatedRow = state.region.anchor.row + generatedCell.offset.row;
        const generatedCol = state.region.anchor.col + generatedCell.offset.col;
        const sheetName = engine.getState().sheets[pivotTable.sheetId]?.name;
        const reference = String.fromCharCode(65 + generatedCol)
          + String(generatedRow + 1);
        const sourceSheetId = engine.getState().sheetOrder[0];
        engine.setCellInput(sourceSheetId, 0, 6, \`=\${sheetName}!\${reference}\`);
        const formulaCell = engine.getCellData(sourceSheetId, 0, 6);
        const generated = engine.getCellData(
          pivotTable.sheetId,
          generatedRow,
          generatedCol,
        );
        return JSON.stringify({
          input: formulaCell?.input ?? '',
          formulaValue: Number(formulaCell?.value?.value ?? formulaCell?.value),
          generatedValue: Number(generated?.value?.value ?? generated?.value),
        });
      })()`,
      JSON.stringify({
        input: "=Sheet2!B3",
        formulaValue: 100,
        generatedValue: 100,
      }),
    );

    await pointerDragPivotField(
      view,
      "pivot-drag-item-pivot-source-1:field:3",
      "rows",
      1,
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const areas = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas;
        return JSON.stringify({
          rows: areas?.rows.map((item) => item.label) ?? [],
          columns: areas?.columns.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({ rows: ["Region", "Product"], columns: [] }),
    );
    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      binding.getSpreadsheetSessionRuntimeBinding().session.undo();
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const areas = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas;
        return JSON.stringify({
          rows: areas?.rows.map((item) => item.label) ?? [],
          columns: areas?.columns.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({ rows: ["Region"], columns: ["Product"] }),
    );
    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      binding.getSpreadsheetSessionRuntimeBinding().session.redo();
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const areas = binding.getSpreadsheetSessionRuntimeBinding()
          .session.pivotTables.getFieldListReadModel()?.areas;
        return JSON.stringify({
          rows: areas?.rows.map((item) => item.label) ?? [],
          columns: areas?.columns.map((item) => item.label) ?? [],
        });
      })()`,
      JSON.stringify({ rows: ["Region", "Product"], columns: [] }),
    );

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const state = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : undefined;
        const generatedCell = state?.layout?.cells.find(
          (cell) => cell.role === 'value'
            && cell.measureId === 'pivot-source-1:measure:2'
            && cell.value !== null,
        );
        if (!pivotTable || !state?.region || !generatedCell) return '';

        const generatedRow = state.region.anchor.row + generatedCell.offset.row;
        const generatedCol = state.region.anchor.col + generatedCell.offset.col;
        const sheetName = engine.getState().sheets[pivotTable.sheetId]?.name;
        const reference = String.fromCharCode(65 + generatedCol)
          + String(generatedRow + 1);
        const sourceSheetId = engine.getState().sheetOrder[0];
        engine.setCellInput(sourceSheetId, 0, 6, \`=\${sheetName}!\${reference}\`);
        const formulaCell = engine.getCellData(sourceSheetId, 0, 6);
        const generated = engine.getCellData(
          pivotTable.sheetId,
          generatedRow,
          generatedCol,
        );
        return JSON.stringify({
          input: formulaCell?.input ?? '',
          formulaValue: Number(formulaCell?.value?.value ?? formulaCell?.value),
          generatedValue: Number(generated?.value?.value ?? generated?.value),
        });
      })()`,
      JSON.stringify({
        input: "=Sheet2!C2",
        formulaValue: 100,
        generatedValue: 100,
      }),
    );

    await waitForExpression(
      view,
      `(() => {
        const data = JSON.parse(localStorage.getItem('msheet-data') ?? '{}');
        const pivotTable = Object.values(data.pivotTables ?? {})[0];
        const sourceSheetId = data.sheetOrder?.[0];
        return JSON.stringify({
          pivotTables: Object.keys(data.pivotTables ?? {}).length,
          pivotSources: Object.keys(data.pivotSources ?? {}).length,
          rows: pivotTable?.definition?.rowFieldIds ?? [],
          formula: data.sheets?.[sourceSheetId]?.cells?.['0,6']?.input ?? '',
        });
      })()`,
      JSON.stringify({
        pivotTables: 1,
        pivotSources: 1,
        rows: [
          "pivot-source-1:field:2",
          "pivot-source-1:field:3",
        ],
        formula: "=Sheet2!C2",
      }),
      6_000,
    );

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const pivotTable = Object.values(engine.getPivotTables())[0];
        const sourceSheetId = engine.getState().sheetOrder[0];
        const formulaCell = engine.getCellData(sourceSheetId, 0, 6);
        const calculatedDateCell = engine.getCellData(sourceSheetId, 1, 0);
        const resultState = pivotTable
          ? engine.getPivotTableResultState(pivotTable.id)
          : undefined;
        const label = pivotTable
          ? resultState?.layout?.cells.find(
              (cell) => cell.role === 'grandTotalLabel',
            )?.value
          : null;
        return JSON.stringify({
          pivotTables: Object.keys(engine.getPivotTables()).length,
          pivotSources: Object.keys(engine.getPivotSources()).length,
          rows: pivotTable?.definition.rowFieldIds ?? [],
          filters: pivotTable?.definition.filters.map(
            (filter) => filter.items.length,
          ) ?? [],
          measures: pivotTable?.definition.measures.map((measure) => ({
            fieldId: measure.sourceFieldId,
            summarizeBy: measure.summarizeBy,
          })) ?? [],
          formula: formulaCell?.input ?? '',
          formulaValue: Number(formulaCell?.value?.value ?? formulaCell?.value),
          calculatedDateSource: calculatedDateCell?.source?.kind ?? null,
          dateKind: resultState?.sourceFields?.find(
            (field) => field.id === 'pivot-source-1:field:1',
          )?.kind ?? null,
          grandTotal: label ?? null,
        });
      })()`,
      JSON.stringify({
        pivotTables: 1,
        pivotSources: 1,
        rows: [
          "pivot-source-1:field:2",
          "pivot-source-1:field:3",
        ],
        filters: [2],
        measures: [
          {
            fieldId: "pivot-source-1:field:5",
            summarizeBy: "average",
          },
          {
            fieldId: "pivot-source-1:field:4",
            summarizeBy: "sum",
          },
        ],
        formula: "=Sheet2!C2",
        formulaValue: 100,
        calculatedDateSource: "formula",
        dateKind: "date",
        grandTotal: "Grand Total",
      }),
      8_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-m2-acceptance-failure",
    );
    throw new Error(
      `Bun WebView PivotTable M2 acceptance test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 45_000);

test("keeps named ranges and charts bound to the latest PivotTable result", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    const rows = [
      ["Region", "Sales"],
      ["North", "10"],
      ["South", "20"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 1);
    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const session = binding.getSpreadsheetSessionRuntimeBinding().session;
      const created = session.pivotTables.createFromSelection();
      if (!created.ok) throw new Error('Expected PivotTable creation to succeed');
      session.sheets.setActiveSheet(created.pivotTable.sheetId);
    })()`);
    await populateActivePivotWithAutomaticFields(view);
    const regionJson = await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const state = runtime.getSpreadsheetRuntime().engine
        .getPivotTableResultState('pivot-table-1');
      if (!state?.region) throw new Error('Expected PivotTable result region');
      return JSON.stringify(state.region.range);
    })()`);
    const region = JSON.parse(String(regionJson)) as {
      start: { row: number; col: number };
      end: { row: number; col: number };
    };
    await waitForGridLayoutReady(view);
    await setSelection(
      view,
      region.start.row,
      region.start.col,
      region.end.row,
      region.end.col,
    );

    await view.click('input[aria-label="Name box"]');
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Name box"]');
      if (!(input instanceof HTMLInputElement)) throw new Error('Missing name box');
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await view.type("PivotReport");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return JSON.stringify(runtime.getSpreadsheetRuntime().engine
          .getNamedRange('PivotReport')?.source ?? null);
      })()`,
      JSON.stringify({ kind: "pivotTableResult", pivotTableId: "pivot-table-1" }),
    );

    await clickButtonByLabel(view, "Insert chart");
    await waitForExpression(
      view,
      `(() => {
        const kind = document.querySelector('[data-testid="chart-editor-source-kind-select"]');
        const pivot = document.querySelector('[data-testid="chart-editor-source-pivot-table-select"]');
        return JSON.stringify({
          kind: kind instanceof HTMLSelectElement ? kind.value : '',
          pivot: pivot instanceof HTMLSelectElement ? pivot.value : '',
        });
      })()`,
      JSON.stringify({ kind: "pivotTableResult", pivot: "pivot-table-1" }),
    );
    await setSelectValueByTestId(view, "chart-editor-source-kind-select", "range");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return runtime.getSpreadsheetRuntime().engine
          .getSheetObject('sheet-object-1')?.chart?.source?.kind ?? '';
      })()`,
      "range",
    );
    await setSelectValueByTestId(
      view,
      "chart-editor-source-kind-select",
      "pivotTableResult",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        return JSON.stringify(runtime.getSpreadsheetRuntime().engine
          .getSheetObject('sheet-object-1')?.chart?.source ?? null);
      })()`,
      JSON.stringify({
        kind: "pivotTableResult",
        pivotTableId: "pivot-table-1",
        orientation: "columns",
      }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="chart-bar-sheet-object-1-0-2"]')?.getAttribute('data-value') ?? ''`,
      "30",
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivotTable = engine.getPivotTable('pivot-table-1');
      if (!pivotTable) throw new Error('Missing PivotTable');
      const updated = engine.updatePivotTableDefinition(pivotTable.id, {
        ...pivotTable.definition,
        grandTotalMode: 'off',
      });
      if (!updated.ok) throw new Error('Expected PivotTable reshape to succeed');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const name = engine.getNamedRange('PivotReport');
        const chart = engine.getSheetObject('sheet-object-1');
        return JSON.stringify({
          end: name?.end ?? null,
          source: chart?.chart?.source ?? null,
          grandTotalBar: !!document.querySelector(
            '[data-testid="chart-bar-sheet-object-1-0-2"]',
          ),
        });
      })()`,
      JSON.stringify({
        end: { row: 2, col: 1 },
        source: {
          kind: "pivotTableResult",
          pivotTableId: "pivot-table-1",
          orientation: "columns",
        },
        grandTotalBar: false,
      }),
    );
    await captureFailure(view, "pivot-result-consumers");
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-result-consumers-failure",
    );
    throw new Error(
      `Bun WebView PivotTable result-consumer test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("generates GETPIVOTDATA when a formula points at a PivotTable value", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    const rows = [
      ["Region", "Sales"],
      ["North", "10"],
      ["South", "20"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 1);
    await view.evaluate(`(async () => {
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const session = binding.getSpreadsheetSessionRuntimeBinding().session;
      const created = session.pivotTables.createFromSelection();
      if (!created.ok) throw new Error('Expected PivotTable creation to succeed');
      session.sheets.setActiveSheet(created.pivotTable.sheetId);
    })()`);
    await populateActivePivotWithAutomaticFields(view);
    const targetJson = await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const state = engine.getPivotTableResultState('pivot-table-1');
      const cell = state?.layout?.cells.find((candidate) => (
        candidate.role === 'value'
        && candidate.coordinates?.row.some(
          (member) => member.displayValue === 'North',
        )
      ));
      if (!state?.region || !cell) throw new Error('Expected PivotTable value cell');
      return JSON.stringify({
        row: state.region.anchor.row + cell.offset.row,
        col: state.region.anchor.col + cell.offset.col,
      });
    })()`);
    const target = JSON.parse(String(targetJson)) as { row: number; col: number };
    await waitForGridLayoutReady(view);

    await clickCell(view, 0, 5);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("=");
    await waitForFormulaBarValue(view, "=");
    await clickCell(view, target.row, target.col);

    const generated = '=GETPIVOTDATA("Sum of Sales",$A$1,"Region","North")';
    await waitForFormulaBarValue(view, generated);
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const sheetId = binding.getSpreadsheetSessionRuntimeBinding()
          .session.getState().activeSheetId;
        const cell = engine.getCellData(sheetId, 0, 5);
        return JSON.stringify({
          input: cell?.input ?? '',
          value: Number(cell?.value?.value ?? cell?.value),
        });
      })()`,
      JSON.stringify({ input: generated, value: 10 }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-getpivotdata-reference-failure",
    );
    throw new Error(
      `Bun WebView PivotTable formula-reference test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 25_000);

test("renders and operates a floating Pivot slicer", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    const rows = [
      ["Region", "Product", "Sales"],
      ["East", "Apples", "10"],
      ["East", "Pears", "20"],
      ["West", "Apples", "5"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);

    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await view.click('[data-testid="pivot-slicer-insert-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-slicer-insert-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-slicer-insert-pivot-source-1:field:1"]');
    await waitForExpression(
      view,
      `JSON.stringify((() => {
        const slicer = document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]');
        const grid = document.querySelector('[data-testid="grid-root"]');
        if (!(slicer instanceof HTMLElement) || !(grid instanceof HTMLElement)) {
          return { visible: false };
        }
        const rect = slicer.getBoundingClientRect();
        const gridRect = grid.getBoundingClientRect();
        return {
          members: slicer.querySelectorAll('[role="option"]').length,
          pointerEvents: getComputedStyle(slicer).pointerEvents,
          visible: rect.right > gridRect.left && rect.left < gridRect.right,
          width: Math.round(rect.width),
        };
      })())`,
      JSON.stringify({
        members: 2,
        pointerEvents: "auto",
        visible: true,
        width: 218,
      }),
    );

    await view.click('[data-member-key="string:4:East"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const pivot = runtime.getSpreadsheetRuntime().engine.getPivotTable('pivot-table-1');
        const filter = pivot?.definition.filters.find((entry) => entry.kind === 'slicerItems');
        return JSON.stringify({
          items: filter?.kind === 'slicerItems' ? filter.items : [],
          summary: document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]')
            ?.textContent?.includes('1 of 2 selected') ?? false,
        });
      })()`,
      JSON.stringify({ items: ["West"], summary: true }),
    );

    await view.click('[data-testid="pivot-slicer-connections-sheet-object-1"]');
    await waitForExpression(
      view,
      `JSON.stringify({
        checked: document.querySelector(
          '[data-testid="pivot-slicer-connection-sheet-object-1-pivot-table-1"]',
        )?.getAttribute('aria-checked') ?? '',
        menu: !!document.querySelector(
          '[data-testid="pivot-slicer-connection-menu-sheet-object-1"]',
        ),
      })`,
      JSON.stringify({ checked: "true", menu: true }),
    );

    await view.click('[data-testid="pivot-slicer-clear-sheet-object-1"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const pivot = runtime.getSpreadsheetRuntime().engine.getPivotTable('pivot-table-1');
        return JSON.stringify({
          filters: pivot?.definition.filters ?? [],
          summary: document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]')
            ?.textContent?.includes('All items') ?? false,
        });
      })()`,
      JSON.stringify({ filters: [], summary: true }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-slicer-failure",
    );
    throw new Error(
      `Bun WebView Pivot slicer test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("renders and operates a floating Pivot timeline", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    const rows = [
      ["Date", "Product", "Sales"],
      [String(buildDateSerial(2024, 1, 5)), "Apples", "10"],
      [String(buildDateSerial(2024, 2, 10)), "Pears", "20"],
      [String(buildDateSerial(2024, 4, 2)), "Apples", "30"],
      [String(buildDateSerial(2025, 1, 10)), "Pears", "40"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const sheetId = binding.getSpreadsheetSessionRuntimeBinding()
        .session.getState().activeSheetId;
      engine.formatCells(
        sheetId,
        [1, 2, 3, 4].map((row) => ({ row, col: 0 })),
        { displayFormat: 'yyyy-mm-dd' },
      );
    })()`);
    await setSelection(view, 0, 0, 4, 2);

    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );

    await view.click('[data-testid="pivot-timeline-insert-trigger"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-timeline-insert-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="pivot-timeline-insert-pivot-source-1:field:1"]');
    await waitForExpression(
      view,
      `JSON.stringify((() => {
        const timeline = document.querySelector(
          '[data-testid="pivot-slicer-sheet-object-1"]',
        );
        const grid = document.querySelector('[data-testid="grid-root"]');
        if (!(timeline instanceof HTMLElement) || !(grid instanceof HTMLElement)) {
          return { visible: false };
        }
        const rect = timeline.getBoundingClientRect();
        const gridRect = grid.getBoundingClientRect();
        return {
          buckets: timeline.querySelectorAll('[data-bucket-key]').length,
          level: timeline.querySelector('select')?.value ?? '',
          pointerEvents: getComputedStyle(timeline).pointerEvents,
          visible: rect.right > gridRect.left && rect.left < gridRect.right,
          wide: rect.width >= 400,
        };
      })())`,
      JSON.stringify({
        buckets: 4,
        level: "month",
        pointerEvents: "auto",
        visible: true,
        wide: true,
      }),
    );

    await view.click('[data-bucket-key="month:2024-04"]');
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const session = binding.getSpreadsheetSessionRuntimeBinding().session;
        const model = session.sheetObjects.getPivotSlicerReadModel('sheet-object-1');
        return JSON.stringify({
          end: model?.timeline?.selectedEndBucketKey ?? null,
          selected: model?.selectedMemberKeys.length ?? 0,
          start: model?.timeline?.selectedStartBucketKey ?? null,
          summary: document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]')
            ?.textContent?.includes('1 of 4 selected') ?? false,
        });
      })()`,
      JSON.stringify({
        end: "month:2024-04",
        selected: 1,
        start: "month:2024-04",
        summary: true,
      }),
    );

    await view.evaluate(`(() => {
      const bucket = document.querySelector('[data-bucket-key="month:2025-01"]');
      if (!(bucket instanceof HTMLButtonElement)) throw new Error('Missing range bucket');
      bucket.dispatchEvent(new MouseEvent('click', {
        bubbles: true,
        cancelable: true,
        shiftKey: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const model = binding.getSpreadsheetSessionRuntimeBinding()
          .session.sheetObjects.getPivotSlicerReadModel('sheet-object-1');
        return JSON.stringify({
          end: model?.timeline?.selectedEndBucketKey ?? null,
          selected: model?.selectedMemberKeys.length ?? 0,
          start: model?.timeline?.selectedStartBucketKey ?? null,
        });
      })()`,
      JSON.stringify({
        end: "month:2025-01",
        selected: 2,
        start: "month:2024-04",
      }),
    );

    await setSelectValueByTestId(
      view,
      "pivot-timeline-level-sheet-object-1",
      "year",
    );
    await waitForExpression(
      view,
      `JSON.stringify({
        buckets: document.querySelectorAll('[data-bucket-key]').length,
        level: document.querySelector(
          '[data-testid="pivot-timeline-level-sheet-object-1"]',
        )?.value ?? '',
      })`,
      JSON.stringify({ buckets: 2, level: "year" }),
    );

    await view.click('[data-testid="pivot-slicer-clear-sheet-object-1"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const pivot = runtime.getSpreadsheetRuntime().engine.getPivotTable('pivot-table-1');
        return JSON.stringify({
          filters: pivot?.definition.filters ?? [],
          summary: document.querySelector('[data-testid="pivot-slicer-sheet-object-1"]')
            ?.textContent?.includes('All items') ?? false,
        });
      })()`,
      JSON.stringify({ filters: [], summary: true }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-timeline-failure",
    );
    throw new Error(
      `Bun WebView Pivot timeline test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);

test("renders a synchronized PivotChart without report totals", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    const rows = [
      ["Region", "Product", "Sales"],
      ["East", "Apples", "10"],
      ["East", "Pears", "20"],
      ["West", "Apples", "5"],
    ];
    for (let row = 0; row < rows.length; row += 1) {
      for (let col = 0; col < rows[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, rows[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 3, 2);

    await clickButtonByLabel(view, "Insert PivotTable");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Create PivotTable"]'))`,
      "true",
    );
    await view.click('[data-testid="create-pivot-table-submit"]');
    await populateActivePivotWithAutomaticFields(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="pivot-table-field-list"]'))`,
      "true",
    );
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivot = engine.getPivotTable('pivot-table-1');
      if (!pivot) throw new Error('Missing PivotTable');
      const result = engine.updatePivotTableDefinition(pivot.id, {
        ...pivot.definition,
        rowFieldIds: ['pivot-source-1:field:1'],
        columnFieldIds: [],
      });
      if (!result.ok) throw new Error('Unable to configure PivotTable');
    })()`);

    await view.click('[data-testid="pivot-chart-insert-trigger"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const object = engine.getSheetObject('sheet-object-1');
        const data = engine.getResolvedChartData('sheet-object-1');
        const overlay = document.querySelector('[data-testid="sheet-object-sheet-object-1"]');
        const grid = document.querySelector('[data-testid="grid-root"]');
        if (!(overlay instanceof HTMLElement) || !(grid instanceof HTMLElement)) {
          return JSON.stringify({ visible: false });
        }
        const rect = overlay.getBoundingClientRect();
        const gridRect = grid.getBoundingClientRect();
        return JSON.stringify({
          bars: document.querySelectorAll('[data-testid^="chart-bar-sheet-object-1-"]').length,
          categories: data?.categories ?? [],
          fields: document.querySelectorAll('[data-testid="pivot-chart-fields-sheet-object-1"] button').length,
          marker: object?.chart?.pivotChart === true,
          pointerEvents: getComputedStyle(overlay).pointerEvents,
          series: data?.series.map((entry) => ({ name: entry.name, values: entry.values })) ?? [],
          title: document.querySelector('[data-testid="chart-editor-panel"]')
            ?.getAttribute('aria-label') ?? '',
          visible: rect.right > gridRect.left && rect.left < gridRect.right,
        });
      })()`,
      JSON.stringify({
        bars: 2,
        categories: ["East", "West"],
        fields: 2,
        marker: true,
        pointerEvents: "auto",
        series: [{ name: "Sum of Sales", values: [30, 5] }],
        title: "PivotChart",
        visible: true,
      }),
    );

    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const engine = runtime.getSpreadsheetRuntime().engine;
      const pivot = engine.getPivotTable('pivot-table-1');
      if (!pivot) throw new Error('Missing PivotTable');
      const result = engine.updatePivotTableDefinition(pivot.id, {
        ...pivot.definition,
        columnFieldIds: ['pivot-source-1:field:2'],
      });
      if (!result.ok) throw new Error('Unable to reshape PivotTable');
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const engine = runtime.getSpreadsheetRuntime().engine;
        const data = engine.getResolvedChartData('sheet-object-1');
        return JSON.stringify({
          categories: data?.categories ?? [],
          legend: document.querySelector(
            '[data-testid="pivot-chart-fields-sheet-object-1"] [data-field-area="legend"]',
          )?.textContent?.includes('Product') ?? false,
          series: data?.series.map((entry) => ({ name: entry.name, values: entry.values })) ?? [],
        });
      })()`,
      JSON.stringify({
        categories: ["East", "West"],
        legend: true,
        series: [
          { name: "Apples", values: [10, 5] },
          { name: "Pears", values: [20, null] },
        ],
      }),
    );

    await view.click(
      '[data-testid="pivot-chart-fields-sheet-object-1"] [data-field-area="axis"]',
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const state = binding.getSpreadsheetSessionRuntimeBinding().session.getState();
        return JSON.stringify({
          chartEditor: !!document.querySelector('[data-testid="chart-editor-panel"]'),
          fieldList: !!document.querySelector('[data-testid="pivot-table-field-list"]'),
          selectedObjectId: state.selectedSheetObjectId,
        });
      })()`,
      JSON.stringify({
        chartEditor: false,
        fieldList: true,
        selectedObjectId: null,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-chart-failure",
    );
    throw new Error(
      `Bun WebView PivotChart test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 25_000);
