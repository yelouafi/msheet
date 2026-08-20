import { waitForExpression } from "./harness";

export async function clickButtonByLabel(view: Bun.WebView, label: string): Promise<void> {
  for (let attempt = 0; attempt < 100; attempt += 1) {
    const result = String(await view.evaluate(`(() => {
      const label = ${JSON.stringify(label)};
      const button = Array.from(document.querySelectorAll("button"))
        .find((entry) => entry.getAttribute("aria-label") === label);
      if (button instanceof HTMLButtonElement) {
        button.click();
        return 'clicked';
      }

      const compactCommandId = {
        'Find': 'find',
        'Insert chart': 'insert-chart',
        'Insert PivotTable': 'insert-pivot-table',
        'Settings': 'settings',
      }[label];
      if (compactCommandId) {
        const compactCommand = document.querySelector(
          '[data-testid="toolbar-more-tools-menu"] [data-command-id="'
            + compactCommandId
            + '"]',
        );
        if (compactCommand instanceof HTMLButtonElement) {
          compactCommand.click();
          return 'clicked';
        }
        const moreTools = Array.from(document.querySelectorAll('button'))
          .find((entry) => entry.getAttribute('aria-label') === 'More tools');
        if (moreTools instanceof HTMLButtonElement
          && moreTools.getAttribute('aria-expanded') !== 'true') {
          moreTools.click();
          return 'waiting-for-compact-command';
        }
      }
      if (label === 'Conditional formatting') {
        const compactCommand = Array.from(
          document.querySelectorAll('[data-testid="toolbar-more-tools-menu"] button'),
        ).find((entry) => entry.textContent?.trim() === label);
        if (compactCommand instanceof HTMLButtonElement) {
          compactCommand.click();
          return 'clicked';
        }
        const moreTools = Array.from(document.querySelectorAll('button'))
          .find((entry) => entry.getAttribute('aria-label') === 'More tools');
        if (moreTools instanceof HTMLButtonElement
          && moreTools.getAttribute('aria-expanded') !== 'true') {
          moreTools.click();
          return 'waiting-for-compact-command';
        }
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

export async function clickButtonByText(view: Bun.WebView, text: string): Promise<void> {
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

export async function clickToolbarCommand(
  view: Bun.WebView,
  commandId: string,
): Promise<void> {
  const directResult = String(await view.evaluate(`(() => {
    const command = Array.from(document.querySelectorAll(
      '[data-command-id="' + ${JSON.stringify(commandId)} + '"]',
    )).find((candidate) => candidate instanceof HTMLButtonElement
      && !candidate.disabled
      && candidate.getBoundingClientRect().width > 0);
    if (!(command instanceof HTMLButtonElement)) return 'missing';
    command.click();
    return 'clicked';
  })()`));
  if (directResult === "clicked") return;

  await clickButtonByLabel(view, "More tools");
  await waitForExpression(
    view,
    `String(document.querySelector('[data-testid="toolbar-more-tools-menu"] [data-command-id="${commandId}"]') instanceof HTMLButtonElement)`,
    "true",
  );
  await view.click(
    `[data-testid="toolbar-more-tools-menu"] [data-command-id="${commandId}"]`,
  );
}

export async function openPageSetupSubmenu(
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

export async function populateActivePivotWithAutomaticFields(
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

export async function revealChartEditorControl(view: Bun.WebView, testId: string): Promise<void> {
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

export async function clickByTestId(view: Bun.WebView, testId: string): Promise<void> {
  await revealChartEditorControl(view, testId);
  await view.evaluate(`document.querySelector(${JSON.stringify(`[data-testid="${testId}"]`)})?.scrollIntoView({ block: "center" })`);
  await Bun.sleep(50);
  await view.click(`[data-testid="${testId}"]`);
}

export async function setTextInputByTestId(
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

export async function setRangeInputByTestId(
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

export async function setSelectValueByTestId(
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

export async function configurePivotValueField(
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

export async function pointerDragPivotField(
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

export async function clickCheckboxByTestId(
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

export async function setColorInputByTestId(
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

export async function pointerDragSheetObjectThroughHitTarget(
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

export async function beginPointerDragSheetObjectThroughHitTarget(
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

export async function finishPointerDragSheetObject(view: Bun.WebView): Promise<void> {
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
