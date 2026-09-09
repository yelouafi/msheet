import {test} from "bun:test";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir, ROOT_DIR} from "./harness";
test("imported embedded images decode and persist in the replacement grid", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/index.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
      const canvas = document.createElement('canvas'); canvas.width = 320; canvas.height = 160;
      const context = canvas.getContext('2d'); context.fillStyle = '#16845a'; context.fillRect(0, 0, 320, 160);
      context.fillStyle = 'white'; context.font = 'bold 32px sans-serif'; context.fillText('Embedded image', 22, 88);
      const outcome = await session.execute({kind: 'image.create', definition: {sheetId: 'sheet-1', name: 'Logo', zIndex: 2,
        anchor: {cell: {row: 3, col: 3}, offsetX: 10, offsetY: 8, width: 320, height: 160},
        image: {contentType: 'image/png', data: canvas.toDataURL('image/png').split(',')[1], title: 'Logo', description: 'Embedded image'}}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Images.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    const decoded = `(() => {const image = document.querySelector('[data-testid="workbook-image-object-1"] img'); return !!image && image.complete && image.naturalWidth === 320 && image.alt === 'Embedded image';})()`;
    await waitForExpression(view, decoded, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-image-object-1"]').focus()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-image-resize-object-1-se"]')`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-images-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await waitForExpression(view, `document.body.textContent.includes('Saved')`, "true");
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, decoded, "true");
  } catch (error) {await captureFailure(view, "workbook-images"); throw error;}
}, 60_000);
