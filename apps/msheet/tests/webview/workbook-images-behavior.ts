import {expect} from "bun:test";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openWorkbookBrowser} from "./workbook-browser";

export async function exerciseEmbeddedImages(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  const imageData = await view.evaluate(`(() => {
    const canvas = document.createElement('canvas'); canvas.width = 320; canvas.height = 160;
    const context = canvas.getContext('2d'); context.fillStyle = '#16845a'; context.fillRect(0, 0, 320, 160);
    return canvas.toDataURL('image/png').split(',')[1];
  })()`);
  const runtime = createWorkbookRuntime({rows: 100, cols: 30}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    expect((await runtime.execute({kind: "image.create", definition: {sheetId: "sheet-1", name: "Logo", zIndex: 2,
      anchor: {cell: {row: 3, col: 3}, offsetX: 10, offsetY: 8, width: 320, height: 160},
      image: {contentType: "image/png", data: String(imageData), title: "Logo", description: "Embedded image"}}})).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {
    const files = new DataTransfer(); files.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Images.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = files.files;
    input.dispatchEvent(new Event('change', {bubbles: true}));
  })()`);
  const decoded = `(() => {const image = document.querySelector('[data-testid="workbook-image-object-1"] img');
    return !!image && image.complete && image.naturalWidth === 320 && image.naturalHeight === 160 && image.alt === 'Embedded image';})()`;
  await ui.wait(decoded); await ui.saved();
  const after = await ui.document();
  await view.click('[data-testid="workbook-image-object-1"]');
  await ui.wait(`!!document.querySelector('[data-testid="workbook-image-resize-object-1-se"]')`);
  await Bun.write(new URL('../../../../.tmp/workbook-images-browser.png', import.meta.url), await view.screenshot({format: "png"}));
  await ui.key("Delete");
  await ui.wait(`!document.querySelector('[data-testid="workbook-image-object-1"]')`);
  expect(Object.keys((await ui.document()).sheetObjects)).toHaveLength(0);
  await view.click('button[aria-label="Undo"]'); await ui.wait(decoded); expect(await ui.document()).toEqual(after);
  await view.click('button[aria-label="Redo"]'); await ui.wait(`!document.querySelector('[data-testid="workbook-image-object-1"]')`);
  await view.click('button[aria-label="Undo"]'); await ui.wait(decoded); expect(await ui.document()).toEqual(after);
  await view.reload(); await ui.wait(decoded); expect(await ui.document()).toEqual(after);
}
