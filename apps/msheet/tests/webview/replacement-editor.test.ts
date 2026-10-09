import { expect, test } from "bun:test";
import { captureFailure, ensureWebviewTmpDir, origin, pressKey, waitForExpression } from "./harness";

test("replacement canvas and editor grow, shrink and align at zoom in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1100, height: 650, dataStore: "ephemeral"});
  try {
    await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
    await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
    const readSize = async () => JSON.parse(String(await view.evaluate(`JSON.stringify((() => {
      const input = document.querySelector('textarea'); const rect = input.getBoundingClientRect();
      const style = getComputedStyle(input);
      return {width: rect.width, height: rect.height, font: parseFloat(style.fontSize), border: parseFloat(style.borderLeftWidth),
        scrollWidth: input.scrollWidth, clientWidth: input.clientWidth, scrollHeight: input.scrollHeight, clientHeight: input.clientHeight};
    })())`)));
    const short = await readSize();
    await view.click("button:nth-of-type(1)");
    await waitForExpression(view, `String(document.querySelector('textarea')?.value.includes('third line'))`, "true");
    await waitForExpression(view, `String(document.querySelector('textarea')?.getBoundingClientRect().height > ${short.height})`, "true");
    const long = await readSize();
    // WebKit may leave button clicks focused on body rather than the button.
    expect(await view.evaluate(`document.activeElement?.tagName`)).not.toBe("TEXTAREA");
    expect(await view.evaluate(`document.querySelector('textarea').selectionStart === document.querySelector('textarea').value.length`)).toBe(true);
    expect(long.width).toBeGreaterThan(short.width);
    expect(long.height).toBeGreaterThan(short.height);
    expect(long.scrollWidth).toBeLessThanOrEqual(long.clientWidth + 1);
    expect(long.scrollHeight).toBeLessThanOrEqual(long.clientHeight + 1);
    expect(await view.evaluate(`(() => {
      const input = document.querySelector('textarea'), shadow = input.previousElementSibling;
      const a = input.getBoundingClientRect(), b = shadow.getBoundingClientRect();
      return a.left === b.left && a.top === b.top && a.width === b.width && a.height === b.height;
    })()`)).toBe(true);
    await captureFailure(view, "replacement-editor-long");
    await view.click("button:nth-of-type(2)");
    await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
    await waitForExpression(view, `String(document.querySelector('textarea')?.getBoundingClientRect().width <= ${short.width + 1})`, "true");
    await view.click("button:nth-of-type(3)");
    await waitForExpression(view, `document.querySelector('[data-testid="zoom"]')?.textContent`, "2");
    const zoomed = await readSize();
    expect(zoomed.font).toBe(short.font * 2);
    expect(zoomed.border).toBe(short.border * 2);
    expect(zoomed.width).toBe(short.width * 2);
    expect(await view.evaluate(`document.querySelector('[data-testid="error"]')?.textContent`)).toBe("");
    await captureFailure(view, "replacement-editor-zoom");
  } catch (error) {
    const screenshot = await captureFailure(view, "replacement-editor-failure");
    throw new Error(`Replacement editor browser check failed: ${error}. Screenshot: ${screenshot}`);
  }
}, 30_000);

test("replacement formula menus retain focus and update only the draft", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1100, height: 650, dataStore: "ephemeral"});
  try {
    await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
    await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
    await view.click('[data-testid="completion-draft"]');
    await view.evaluate(`document.querySelector('textarea').focus()`);
    const selector = '[data-testid="formula-autocomplete-option-0"]';
    await waitForExpression(view, `String(!!document.querySelector('${selector}'))`, "true");
    expect(await view.evaluate(`getComputedStyle(document.querySelector('[data-testid="formula-autocomplete-menu"]')).position`)).toBe("fixed");
    expect(await view.evaluate(`(() => {
      const input = document.querySelector('textarea').getBoundingClientRect();
      const option = document.querySelector('${selector}').getBoundingClientRect();
      return option.width > 0 && option.top >= input.bottom && option.right <= innerWidth && option.bottom <= innerHeight;
    })()`)).toBe(true);
    await captureFailure(view, "replacement-editor-completion");
    await view.click(selector);
    await waitForExpression(view, `document.querySelector('textarea')?.value`, "=SUM(");
    expect(await view.evaluate(`document.activeElement === document.querySelector('textarea')`)).toBe(true);
    expect(await view.evaluate(`document.querySelector('textarea').selectionStart`)).toBe(5);
    await view.click('[data-testid="signature-draft"]');
    await view.evaluate(`document.querySelector('textarea').focus()`);
    await waitForExpression(view, `String(!!document.querySelector('[data-testid="formula-signature-option-109"]'))`, "true");
    await view.evaluate(`document.querySelector('[data-testid="formula-signature-option-109"]').scrollIntoView({block:'nearest'})`);
    expect(await view.evaluate(`document.querySelector('textarea').scrollLeft`)).toBe(0);
    await captureFailure(view, "replacement-editor-signature");
    await view.click('[data-testid="formula-signature-option-109"]');
    await waitForExpression(view, `document.querySelector('textarea')?.value`, "=SUBTOTAL(109,A1:A3)");
    expect(await view.evaluate(`document.activeElement === document.querySelector('textarea')`)).toBe(true);
    expect(await view.evaluate(`document.querySelector('textarea').selectionStart`)).toBe(13);
    expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("0");
    expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
  } catch (error) {
    const screenshot = await captureFailure(view, "replacement-editor-menu-failure");
    throw new Error(`Replacement formula menu check failed: ${error}. Screenshot: ${screenshot}`);
  }
}, 30_000);

test("replacement grid routes cell hits, typing, commit and keyboard navigation", async () => {
  await using view = new Bun.WebView({width: 1100, height: 650, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await pressKey(view, "Escape");
  await waitForExpression(view, `document.activeElement?.dataset.testid`, "workbook-grid");
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    const clientX = rect.left + 160, clientY = rect.top + 65;
    document.elementFromPoint(clientX, clientY).dispatchEvent(new PointerEvent('pointerdown', {bubbles:true,cancelable:true,isPrimary:true,button:0,clientX,clientY}));
  })()`);
  await waitForExpression(view, `document.querySelector('[data-testid="active-cell"]').textContent`, "1,1");
  await pressKey(view, "h");
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "h");
  await view.type("ello");
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "hello");
  await pressKey(view, "Enter");
  await waitForExpression(view, `document.querySelector('[data-testid="cell-b2"]').textContent`, "hello");
  await waitForExpression(view, `document.activeElement?.dataset.testid`, "workbook-grid");
  expect(await view.evaluate(`document.querySelector('[data-testid="active-cell"]').textContent`)).toBe("2,1");
  await pressKey(view, "ArrowRight");
  await waitForExpression(view, `document.querySelector('[data-testid="active-cell"]').textContent`, "2,2");
  expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("1");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement grid retains released drag ranges across edit commit and formula picking", async () => {
  await using view = new Bun.WebView({width: 1100, height: 650, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  const drag = async (pointerId: number, from: {x: number; y: number}, to: {x: number; y: number}) => {
    await view.evaluate(`(() => {
      const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
      for (const [type, point] of [['pointerdown', ${JSON.stringify(from)}], ['pointermove', ${JSON.stringify(to)}], ['pointerup', ${JSON.stringify(to)}]]) {
        root.dispatchEvent(new PointerEvent(type, {bubbles:true, cancelable:true, isPrimary:true, pointerId:${pointerId}, button:0, clientX:rect.left+point.x, clientY:rect.top+point.y}));
      }
    })()`);
  };
  await drag(8, {x: 160, y: 65}, {x: 360, y: 115});
  await waitForExpression(view, `document.querySelector('[data-testid="selection"]').textContent`, JSON.stringify([{start: {row: 1, col: 1}, end: {row: 3, col: 3}}]));
  await waitForExpression(view, `document.activeElement?.dataset.testid`, "workbook-grid");
  expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("1");
  await pressKey(view, "=");
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "=");
  await drag(9, {x: 60, y: 35}, {x: 260, y: 90});
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "=A1:C3");
  expect(await view.evaluate(`document.activeElement === document.querySelector('textarea')`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("1");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement wheel scrolling keeps painted cells, hit testing and editor placement aligned", async () => {
  await using view = new Bun.WebView({width: 1100, height: 650, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await pressKey(view, "Escape");
  await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new WheelEvent('wheel', {bubbles:true,cancelable:true,deltaY:240}))`);
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    const init = {bubbles:true,cancelable:true,isPrimary:true,pointerId:1,button:0,clientX:rect.left+160,clientY:rect.top+65};
    grid.dispatchEvent(new PointerEvent('pointerdown', init)); grid.dispatchEvent(new PointerEvent('pointerup', init));
  })()`);
  await waitForExpression(view, `document.querySelector('[data-testid="active-cell"]').textContent`, "11,1");
  await pressKey(view, "x");
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "x");
  const top = Number(await view.evaluate(`document.querySelector('textarea').getBoundingClientRect().top`));
  await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new WheelEvent('wheel', {bubbles:true,cancelable:true,deltaY:24}))`);
  await waitForExpression(view, `String(document.querySelector('textarea').getBoundingClientRect().top)`, String(top - 24));
  expect(await view.evaluate(`document.activeElement === document.querySelector('textarea')`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("0");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
  await captureFailure(view, "replacement-grid-scrolled-editor");
}, 30_000);

test("replacement keyboard navigation reveals offscreen destinations", async () => {
  await using view = new Bun.WebView({width: 1100, height: 650, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await pressKey(view, "Escape");
  for (let index = 0; index < 25; index++) await pressKey(view, "ArrowDown");
  await waitForExpression(view, `document.querySelector('[data-testid="active-cell"]').textContent`, "25,0");
  await pressKey(view, "x");
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "x");
  expect(await view.evaluate(`(() => {
    const input = document.querySelector('textarea').getBoundingClientRect(), grid = document.querySelector('[data-testid="workbook-grid"]').getBoundingClientRect();
    return input.top >= grid.top + 24 && input.bottom <= grid.bottom - 12;
  })()`)).toBe(true);
  expect(await view.evaluate(`document.activeElement === document.querySelector('textarea')`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("0");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement editor cannot paint or intercept input over frozen panes", async () => {
  await using view = new Bun.WebView({width: 1100, height: 700, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="frozen-draft"]');
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "Frozen-pane body editor");
  await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new WheelEvent('wheel', {bubbles:true,cancelable:true,deltaX:50,deltaY:12}))`);
  await waitForExpression(view, `document.querySelector('textarea').parentElement.style.clipPath`, "inset(12px 0px 0px 50px)");
  expect(await view.evaluate(`(() => {
    const rect = document.querySelector('[data-testid="workbook-grid"]').getBoundingClientRect(), input = document.querySelector('textarea');
    return document.elementFromPoint(rect.left + 125, rect.top + 54) !== input
      && document.elementFromPoint(rect.left + 160, rect.top + 54) === input;
  })()`)).toBe(true);
  await captureFailure(view, "replacement-editor-frozen-clip");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement checkbox controls toggle the painted workbook value", async () => {
  await using view = new Bun.WebView({width: 1100, height: 700, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="checkbox-setup"]');
  const selector = '[data-testid="data-validation-checkbox-1-1"]';
  await waitForExpression(view, `document.querySelector('${selector}')?.getAttribute('aria-checked')`, "false");
  expect(await view.evaluate(`(() => {const b=document.querySelector('${selector}'), r=b.getBoundingClientRect();return document.elementFromPoint(r.left+r.width/2,r.top+r.height/2) === b;})()`)).toBe(true);
  await view.click(selector);
  await waitForExpression(view, `document.querySelector('${selector}')?.getAttribute('aria-checked')`, "true");
  expect(await view.evaluate(`document.querySelector('[data-testid="cell-b2"]').textContent`)).toBe("true");
  await view.click(selector);
  await waitForExpression(view, `document.querySelector('${selector}')?.getAttribute('aria-checked')`, "false");
  expect(await view.evaluate(`document.querySelector('[data-testid="cell-b2"]').textContent`)).toBe("false");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement growing editor leaves scrollbar tracks available for pointer input", async () => {
  await using view = new Bun.WebView({width: 1100, height: 700, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await pressKey(view, "Escape");
  await view.evaluate(`(() => {
    const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
    const init = {bubbles:true,cancelable:true,isPrimary:true,pointerId:1,button:0,clientX:rect.left+900,clientY:rect.top+445};
    root.dispatchEvent(new PointerEvent('pointerdown', init)); root.dispatchEvent(new PointerEvent('pointerup', init));
  })()`);
  await pressKey(view, "x");
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "x");
  await view.click("button:nth-of-type(1)");
  await waitForExpression(view, `String(document.querySelector('textarea')?.value.includes('third line'))`, "true");
  expect(await view.evaluate(`(() => {
    const input = document.querySelector('textarea'), rect = input.getBoundingClientRect();
    const grid = document.querySelector('[data-testid="workbook-grid"]').getBoundingClientRect();
    return rect.right > grid.right - 12 && rect.bottom > grid.bottom - 12
      && document.elementFromPoint(grid.right - 6, rect.top + 6) !== input
      && document.elementFromPoint(rect.left + 6, grid.bottom - 6) !== input
      && document.elementFromPoint(rect.left + 6, rect.top + 6) === input;
  })()`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement selection and formula drags autoscroll until pointer release", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await pressKey(view, "Escape");
  const pointer = async (type: string, x: number, y: number) => view.evaluate(`(() => {
    const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
    root.dispatchEvent(new PointerEvent('${type}', {bubbles:true,cancelable:true,isPrimary:true,pointerId:5,button:0,clientX:rect.left+${x},clientY:rect.top+${y}}));
  })()`);
  await pointer("pointerdown", 160, 65); await pointer("pointermove", 160, 600);
  await waitForExpression(view, `String(JSON.parse(document.querySelector('[data-testid="selection"]').textContent)[0].end.row >= 25)`, "true");
  await pointer("pointerup", 160, 600);
  const released = await view.evaluate(`document.querySelector('[data-testid="selection"]').textContent`);
  await view.evaluate(`new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(resolve))))`);
  expect(await view.evaluate(`document.querySelector('[data-testid="selection"]').textContent`)).toBe(released);
  await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new WheelEvent('wheel', {bubbles:true,cancelable:true,deltaY:-10000}))`);
  await pressKey(view, "=");
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "=");
  await pointer("pointerdown", 260, 90); await pointer("pointermove", 260, 600);
  await waitForExpression(view, `String(Number(document.querySelector('textarea')?.value.match(/C(\\d+)$/)?.[1]) >= 26)`, "true");
  await pointer("pointerup", 260, 600);
  expect(await view.evaluate(`document.activeElement === document.querySelector('textarea')`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("0");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement formula header drags insert whole columns and rows", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await pressKey(view, "Escape"); await pressKey(view, "=");
  const pointer = async (type: string, x: number, y: number) => view.evaluate(`(() => {
    const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
    root.dispatchEvent(new PointerEvent('${type}', {bubbles:true,cancelable:true,isPrimary:true,pointerId:7,button:0,clientX:rect.left+${x},clientY:rect.top+${y}}));
  })()`);
  await pointer("pointerdown", 200, 10); await pointer("pointermove", 400, 10); await pointer("pointerup", 400, 10);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "=B1:D100");
  await pointer("pointerdown", 20, 65); await pointer("pointermove", 20, 115); await pointer("pointerup", 20, 115);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "=A2:AD4");
  expect(await view.evaluate(`document.activeElement === document.querySelector('textarea')`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("0");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement table filter menu applies and clears value choices", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="table-totals-setup"]');
  await waitForExpression(view, `String(!!document.querySelector('[data-testid="workbook-table-filter-1"]'))`, "true");
  await view.click('[data-testid="workbook-table-filter-1"]');
  await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-table-filter-search");
  await captureFailure(view, "replacement-table-filter-menu");
  await view.click('[data-testid="workbook-table-filter-all"]');
  await view.click('[data-testid="workbook-table-filter-value-0"]');
  await view.click('[data-testid="workbook-table-filter-apply"]');
  await waitForExpression(view, `document.querySelector('[data-testid="filtered-rows"]').textContent`, JSON.stringify({2: true}));
  await view.click('[data-testid="workbook-table-filter-1"]');
  await view.click('[data-testid="workbook-table-filter-clear"]');
  await waitForExpression(view, `document.querySelector('[data-testid="filtered-rows"]').textContent`, "{}");
  await view.click('[data-testid="workbook-table-filter-1"]');
  await pressKey(view, "Escape");
  expect(await view.evaluate(`document.activeElement?.getAttribute('data-testid')`)).toBe("workbook-table-filter-1");
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-menu"]') === null`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement totals picker updates the calculated table total", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="table-totals-setup"]');
  const selector = '[data-testid="workbook-table-total-function"]';
  await waitForExpression(view, `document.querySelector('${selector}')?.value`, "none");
  expect(await view.evaluate(`(() => {const input=document.querySelector('${selector}'), r=input.getBoundingClientRect();return document.elementFromPoint(r.left+r.width/2,r.top+r.height/2) === input;})()`)).toBe(true);
  await view.evaluate(`(() => {const input=document.querySelector('${selector}');input.value='sum';input.dispatchEvent(new Event('change',{bubbles:true}));})()`);
  await waitForExpression(view, `document.querySelector('${selector}')?.value`, "sum");
  await waitForExpression(view, `document.querySelector('[data-testid="cell-b4"]').textContent`, JSON.stringify({kind: "number", value: 10}));
  await captureFailure(view, "replacement-table-total");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement header resize previews and commits a column width", async () => {
  await using view = new Bun.WebView({width: 1100, height: 700, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await pressKey(view, "Escape");
  const pointer = async (type: string, x: number) => view.evaluate(`(() => {
    const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
    root.dispatchEvent(new PointerEvent('${type}', {bubbles:true,cancelable:true,isPrimary:true,pointerId:2,button:0,clientX:rect.left+${x},clientY:rect.top+10}));
  })()`);
  await pointer("pointermove", 150);
  await waitForExpression(view, `getComputedStyle(document.querySelector('canvas')).cursor`, "col-resize");
  await pointer("pointerdown", 150); await pointer("pointermove", 200);
  await waitForExpression(view, `document.querySelector('[data-testid="workbook-resize-preview"]')?.style.left`, "200px");
  expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("0");
  await pointer("pointerup", 200);
  await waitForExpression(view, `document.querySelector('[data-testid="undo-depth"]').textContent`, "1");
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-resize-preview"]') === null`)).toBe(true);
  await pressKey(view, "x");
  await waitForExpression(view, `String(document.querySelector('textarea')?.getBoundingClientRect().width)`, "150");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement grid header hits select complete rows and columns", async () => {
  await using view = new Bun.WebView({width: 1100, height: 700, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await pressKey(view, "Escape");
  const click = async (x: number, y: number) => view.evaluate(`(() => {
    const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
    document.elementFromPoint(rect.left+${x},rect.top+${y}).dispatchEvent(new PointerEvent('pointerdown', {bubbles:true,cancelable:true,isPrimary:true,pointerId:1,button:0,clientX:rect.left+${x},clientY:rect.top+${y}}));
  })()`);
  await click(20, 65);
  await waitForExpression(view, `document.querySelector('[data-testid="selection"]').textContent`, JSON.stringify([{start:{row:1,col:0},end:{row:1,col:29}}]));
  await view.evaluate(`(() => {
    const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
    const init = {bubbles:true,cancelable:true,isPrimary:true,pointerId:1,clientX:rect.left+20,clientY:rect.top+115};
    root.dispatchEvent(new PointerEvent('pointermove', init)); root.dispatchEvent(new PointerEvent('pointerup', init));
  })()`);
  await waitForExpression(view, `document.querySelector('[data-testid="selection"]').textContent`, JSON.stringify([{start:{row:1,col:0},end:{row:3,col:29}}]));
  await click(260, 10);
  await waitForExpression(view, `document.querySelector('[data-testid="selection"]').textContent`, JSON.stringify([{start:{row:0,col:2},end:{row:99,col:2}}]));
  await click(20, 10);
  await waitForExpression(view, `document.querySelector('[data-testid="selection"]').textContent`, JSON.stringify([{start:{row:0,col:0},end:{row:99,col:29}}]));
  expect(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`)).toBe("0");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);


test("replacement table conditions apply and reopen in the browser", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="table-totals-setup"]');
  await waitForExpression(view, `String(!!document.querySelector('[data-testid="workbook-table-filter-1"]'))`, "true");
  await view.click('[data-testid="workbook-table-filter-1"]');
  await view.click('[data-testid="workbook-table-filter-mode-conditions"]');
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-apply"]').disabled`)).toBe(true);
  await view.evaluate(`(() => {
    const select = document.querySelector('[data-testid="workbook-table-filter-condition-0-operator"]');
    select.value = 'greaterThan'; select.dispatchEvent(new Event('change', {bubbles: true}));
  })()`);
  await view.click('[data-testid="workbook-table-filter-condition-0-value"]');
  await view.type("5");
  await captureFailure(view, "replacement-table-filter-conditions");
  await view.click('[data-testid="workbook-table-filter-apply"]');
  await waitForExpression(view, `document.querySelector('[data-testid="filtered-rows"]').textContent`, JSON.stringify({1: true}));
  await view.click('[data-testid="workbook-table-filter-1"]');
  await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-table-filter-condition-0-operator");
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-condition-0-value"]').value`)).toBe("5");
  await view.click('[data-testid="workbook-table-filter-clear"]');
  await waitForExpression(view, `document.querySelector('[data-testid="filtered-rows"]').textContent`, "{}");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);


test("replacement table colors filter and sort through the browser menu", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="table-color-setup"]');
  await waitForExpression(view, `String(!!document.querySelector('[data-testid="workbook-table-filter-1"]'))`, "true");
  await view.click('[data-testid="workbook-table-filter-1"]');
  await view.click('[data-testid="workbook-table-filter-mode-color"]');
  await view.click('[data-testid="workbook-table-filter-color-bgColor-1"]');
  await captureFailure(view, "replacement-table-filter-colors");
  await view.click('[data-testid="workbook-table-filter-apply"]');
  await waitForExpression(view, `document.querySelector('[data-testid="filtered-rows"]').textContent`, JSON.stringify({1: true}));
  await view.click('[data-testid="workbook-table-filter-1"]');
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-color-bgColor-1"]').checked`)).toBe(true);
  await view.click('[data-testid="workbook-table-filter-clear"]');
  await waitForExpression(view, `document.querySelector('[data-testid="filtered-rows"]').textContent`, "{}");
  await view.click('[data-testid="workbook-table-filter-1"]');
  await view.click('[data-testid="workbook-table-filter-mode-color"]');
  await view.click('[data-testid="workbook-table-sort-color-bgColor-1"]');
  await waitForExpression(view, `document.querySelector('[data-testid="cell-b2"]').textContent`, JSON.stringify({kind: "number", value: 7}));
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-menu"]') === null`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement range colors filter and sort through the browser menu", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="range-filter-setup"]');
  await waitForExpression(view, `String(!!document.querySelector('[data-testid="workbook-table-filter-1"]'))`, "true");
  await view.click('[data-testid="workbook-table-filter-1"]');
  await view.click('[data-testid="workbook-table-filter-mode-color"]');
  await view.click('[data-testid="workbook-table-filter-color-bgColor-1"]');
  await captureFailure(view, "replacement-range-filter-colors");
  await view.click('[data-testid="workbook-table-filter-apply"]');
  await waitForExpression(view, `document.querySelector('[data-testid="filtered-rows"]').textContent`, JSON.stringify({1: true}));
  await view.click('[data-testid="workbook-table-filter-1"]');
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-color-bgColor-1"]').checked`)).toBe(true);
  await view.click('[data-testid="workbook-table-filter-clear"]');
  await waitForExpression(view, `document.querySelector('[data-testid="filtered-rows"]').textContent`, "{}");
  await view.click('[data-testid="workbook-table-filter-1"]');
  await view.click('[data-testid="workbook-table-filter-mode-color"]');
  await view.click('[data-testid="workbook-table-sort-color-bgColor-1"]');
  await waitForExpression(view, `document.querySelector('[data-testid="cell-b2"]').textContent`, JSON.stringify({kind: "number", value: 7}));
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-table-filter-menu"]') === null`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="cell-b4"]').textContent`)).toBe(JSON.stringify({kind: "number", value: 0}));
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement table handle previews, commits and cancels resizing", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="table-color-setup"]');
  const readRange = `document.querySelector('[data-testid="table-range"]').textContent`;
  const original = JSON.stringify({start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await waitForExpression(view, readRange, original);
  const pointer = (type: string, x: number, y: number) => view.evaluate(`(() => {
    const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
    root.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, {bubbles: true, isPrimary: true, button: 0, pointerId: 31, clientX: rect.left + ${x}, clientY: rect.top + ${y}}));
  })()`);
  await pointer("pointerdown", 250, 96); await pointer("pointermove", 350, 144);
  expect(await view.evaluate(readRange)).toBe(original);
  await captureFailure(view, "replacement-table-resize-preview");
  await pointer("pointerup", 350, 144);
  await waitForExpression(view, readRange, JSON.stringify({start: {row: 0, col: 0}, end: {row: 4, col: 2}}));
  await pointer("pointerdown", 350, 144); await pointer("pointermove", 450, 168);
  await pressKey(view, "Escape"); await pointer("pointerup", 450, 168);
  expect(await view.evaluate(readRange)).toBe(JSON.stringify({start: {row: 0, col: 0}, end: {row: 4, col: 2}}));
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement table resize autoscrolls while the pointer stays beyond the grid edge", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="table-color-setup"]');
  await waitForExpression(view, `String(!!document.querySelector('[data-testid="workbook-table-filter-1"]'))`, "true");
  const depth = Number(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`));
  const pointer = (type: string, x: number, y: number) => view.evaluate(`(() => {
    const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
    root.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, {bubbles: true, isPrimary: true, button: 0, pointerId: 41, clientX: rect.left + ${x}, clientY: rect.top + ${y}}));
  })()`);
  await pointer("pointerdown", 250, 96); await pointer("pointermove", 1100, 580);
  await view.evaluate(`new Promise(resolve => {let remaining = 45; const tick = () => --remaining ? requestAnimationFrame(tick) : resolve(true); requestAnimationFrame(tick);})`);
  expect(await view.evaluate(`JSON.parse(document.querySelector('[data-testid="table-range"]').textContent).end.row`)).toBe(2);
  await pointer("pointermove", 900, 400);
  await captureFailure(view, "replacement-table-resize-autoscroll");
  await pointer("pointerup", 900, 400);
  await waitForExpression(view, `String(JSON.parse(document.querySelector('[data-testid="table-range"]').textContent).end.row > 24)`, "true");
  expect(await view.evaluate(`JSON.parse(document.querySelector('[data-testid="table-range"]').textContent).end.col`)).toBeGreaterThan(10);
  expect(Number(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`))).toBe(depth + 1);
  expect(await view.evaluate(`document.querySelector('[data-testid="active-cell"]').textContent`)).toBe("0,0");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test.each([false, true])("replacement grid preserves copy-time formulas through browser clipboard events (multi=%s)", async multi => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1100, height: 650, dataStore: "ephemeral"});
  try {
    await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
    await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
    await view.click(multi ? '[data-testid="clipboard-multi-setup"]' : '[data-testid="clipboard-setup"]');
    await waitForExpression(view, `document.querySelector('[data-testid="undo-depth"]')?.textContent`, "1");
    expect(await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      window.__clipboardTestData = new DataTransfer();
      grid.dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: window.__clipboardTestData}));
      return window.__clipboardTestData.getData('text/plain');
    })()`)).toBe(multi ? "3\t6\n\t\n7\t14" : "3\t6");
    await view.click('[data-testid="clipboard-target"]');
    await waitForExpression(view, `document.querySelector('[data-testid="active-cell"]')?.textContent`, "3,2");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: window.__clipboardTestData}));
    })()`);
    await waitForExpression(view, `JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent)?.input`, "=C4*2");
    expect(await view.evaluate(`JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent).value.value`)).toBe(6);
    if (multi) {
      await waitForExpression(view, `JSON.parse(document.querySelector('[data-testid="clipboard-multi-result"]').textContent)?.input`, "=C6*2");
      expect(await view.evaluate(`JSON.parse(document.querySelector('[data-testid="clipboard-multi-result"]').textContent).value.value`)).toBe(14);
    }
    await captureFailure(view, multi ? "replacement-multi-copied-range-outline" : "replacement-copied-range-outline");
    expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
  } catch (error) {
    await captureFailure(view, "replacement-rich-clipboard-failure"); throw error;
  }
});

test("replacement autofill previews a series, commits once and cancels Escape", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="autofill-setup"]');
  const selection = `document.querySelector('[data-testid="selection"]').textContent`;
  await waitForExpression(view, selection, JSON.stringify([{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]));
  const depth = Number(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`));
  const pointer = (type: string, x: number, y: number) => view.evaluate(`(() => {
    const root = document.querySelector('[data-testid="workbook-grid"]'), rect = root.getBoundingClientRect();
    root.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, {bubbles: true, isPrimary: true, button: 0, pointerId: 51, clientX: rect.left + ${x}, clientY: rect.top + ${y}}));
  })()`);
  await pointer("pointerdown", 150, 72); await pointer("pointermove", 100, 130);
  expect(await view.evaluate(`document.querySelector('[data-testid="cell-a5"]').textContent`)).toBe("");
  await captureFailure(view, "replacement-autofill-preview");
  await pointer("pointerup", 100, 130);
  await waitForExpression(view, `document.querySelector('[data-testid="cell-a5"]').textContent`, "9");
  expect(Number(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`))).toBe(depth + 1);
  const expanded = JSON.stringify([{start: {row: 0, col: 0}, end: {row: 4, col: 0}}]);
  await waitForExpression(view, selection, expanded);
  await pointer("pointerdown", 150, 144); await pointer("pointermove", 100, 202);
  await pressKey(view, "Escape"); await pointer("pointerup", 100, 202);
  expect(await view.evaluate(selection)).toBe(expanded);
  expect(Number(await view.evaluate(`document.querySelector('[data-testid="undo-depth"]').textContent`))).toBe(depth + 1);
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement portable clipboard preserves multi-area formulas across page reload", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  const url = `${origin}/tests/webview/fixtures/replacement-editor.html`;
  await view.navigate(url);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="clipboard-multi-setup"]');
  await waitForExpression(view, `document.querySelector('[data-testid="undo-depth"]')?.textContent`, "1");
  const encoded = String(await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer();
    grid.dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: data}));
    return JSON.stringify({'text/plain': data.getData('text/plain'), 'application/x-msheet-ranges+json': data.getData('application/x-msheet-ranges+json')});
  })()`));
  expect(JSON.parse(encoded)['application/x-msheet-ranges+json']).toContain('"version":1');
  await view.navigate(`${url}?fresh=1`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="clipboard-setup"]');
  await view.click('[data-testid="clipboard-target"]');
  await waitForExpression(view, `document.querySelector('[data-testid="active-cell"]')?.textContent`, "3,2");
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(), fields = JSON.parse(${JSON.stringify(encoded)});
    for (const [type, value] of Object.entries(fields)) data.setData(type, value);
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));
  })()`);
  await waitForExpression(view, `JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent)?.input`, "=C4*2");
  await waitForExpression(view, `JSON.parse(document.querySelector('[data-testid="clipboard-multi-result"]').textContent)?.input`, "=C6*2");
  expect(await view.evaluate(`JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent).value.value`)).toBe(6);
  expect(await view.evaluate(`JSON.parse(document.querySelector('[data-testid="clipboard-multi-result"]').textContent).value.value`)).toBe(14);
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement browser paste accepts the legacy rich clipboard envelope", async () => {
  await using view = new Bun.WebView({width: 1100, height: 750, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="clipboard-setup"]'); await view.click('[data-testid="clipboard-target"]');
  await waitForExpression(view, `document.querySelector('[data-testid="active-cell"]')?.textContent`, "3,2");
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', '3\\t6');
    data.setData('application/x-msheet', JSON.stringify({clipboardMode: 'copy', clipboard: {
      sourceSheetId: 'legacy', sourceSheetName: 'Source', bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}},
      cells: {'0,0': {input: '3', calculatedValue: {kind: 'number', value: 3}, valueText: '3'},
        '0,1': {input: '=A1*2', calculatedValue: {kind: 'number', value: 6}, valueText: '6'}}
    }}));
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));
  })()`);
  await waitForExpression(view, `JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent)?.input`, "=C4*2");
  expect(await view.evaluate(`JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent).value.value`)).toBe(6);
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement Paste Special dialog pastes captured formula results and restores focus", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1100, height: 800, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html?pasteSpecial=1`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="clipboard-setup"]');
  await waitForExpression(view, `document.querySelector('[data-testid="undo-depth"]')?.textContent`, "1");
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    grid.dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: new DataTransfer()}));
  })()`);
  await view.click('[data-testid="clipboard-target"]');
  await view.click('[data-testid="workbook-paste-special-open"]');
  await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-paste-mode-values");
  await captureFailure(view, "replacement-paste-special-dialog");
  await view.click('[data-testid="workbook-paste-special-apply"]');
  await waitForExpression(view, `JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent)?.input`, "6");
  expect(await view.evaluate(`JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent).value.value`)).toBe(6);
  await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-paste-special-dialog"]') === null`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement imported clipboard enables Paste Special without a local capture", async () => {
  await using view = new Bun.WebView({width: 1100, height: 800, dataStore: "ephemeral"});
  const url = `${origin}/tests/webview/fixtures/replacement-editor.html?pasteSpecial=1`;
  await view.navigate(url);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="clipboard-setup"]');
  await waitForExpression(view, `document.querySelector('[data-testid="undo-depth"]')?.textContent`, "1");
  const encoded = String(await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const data = new DataTransfer();
    grid.dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: data}));
    return JSON.stringify({'text/plain': data.getData('text/plain'), 'application/x-msheet-ranges+json': data.getData('application/x-msheet-ranges+json')});
  })()`));
  await view.navigate(`${url}&fresh=1`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="clipboard-setup"]'); await view.click('[data-testid="clipboard-target"]');
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const data = new DataTransfer();
    for (const [type, text] of Object.entries(JSON.parse(${JSON.stringify(encoded)}))) data.setData(type, text);
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));
  })()`);
  await waitForExpression(view, `JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent)?.input`, "=C4*2");
  expect(await view.evaluate(`document.querySelector('[data-testid="clipboard-mode"]').textContent`)).toBe("");
  await view.click('[data-testid="workbook-paste-special-open"]');
  await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-paste-mode-values");
  await view.click('[data-testid="workbook-paste-special-apply"]');
  await waitForExpression(view, `JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent)?.input`, "6");
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);

test("replacement quick Paste Special pastes values and formulas without a dialog", async () => {
  await using view = new Bun.WebView({width: 1100, height: 800, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/replacement-editor.html?pasteSpecial=1`);
  await waitForExpression(view, `document.querySelector('textarea')?.value`, "short");
  await view.click('[data-testid="clipboard-setup"]');
  await waitForExpression(view, `document.querySelector('[data-testid="undo-depth"]')?.textContent`, "1");
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    grid.dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: new DataTransfer()}));
  })()`);
  await view.click('[data-testid="clipboard-target"]');
  for (const [mode, input] of [["values", "6"], ["formula", "=C4*2"]]) {
    await view.evaluate(`(() => {
      const select = document.querySelector('[data-testid="workbook-paste-special-quick"]');
      select.focus(); select.value = ${JSON.stringify(mode)}; select.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `JSON.parse(document.querySelector('[data-testid="clipboard-result"]').textContent)?.input`, input);
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
    expect(await view.evaluate(`document.querySelector('[data-testid="workbook-paste-special-quick"]').value`)).toBe("");
    expect(await view.evaluate(`document.querySelector('[role="dialog"]') === null`)).toBe(true);
  }
  expect(await view.evaluate(`document.querySelector('[data-testid="error"]').textContent`)).toBe("");
}, 30_000);
