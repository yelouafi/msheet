import {expect, test} from "bun:test";
import {origin, waitForExpression, captureFailure} from "./harness";

// Real DragEvent/DataTransfer in the browser: file drags are cancelled and open like File > Open…; text drags are left alone.
const fire = (type: string, files: string) => `(() => {
  const data = new DataTransfer();
  for (const [name, text] of ${files}) data.items.add(new File([text], name));
  const event = new DragEvent(${JSON.stringify(type)}, {bubbles: true, cancelable: true, dataTransfer: data});
  document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(event);
  // A synthetic event cannot set dropEffect (only a real drag session can); the jsdom tests cover it.
  return event.defaultPrevented;
})()`;

test("a dropped CSV reaches the import preview and an unsupported file is refused", async () => {
  await using view = new Bun.WebView({width: 1000, height: 700, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    expect(await view.evaluate(`(() => {
      const data = new DataTransfer(); data.setData('text/plain', 'x');
      const event = new DragEvent('dragover', {bubbles: true, cancelable: true, dataTransfer: data});
      document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(event);
      return event.defaultPrevented + "," + !!document.querySelector('[data-testid="workbook-drop-overlay"]');
    })()`)).toBe("false,false");
    expect(await view.evaluate(fire("dragenter", `[["sales.csv", "a"]]`))).toBe(true);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-drop-overlay"]')`, "true");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-drop-overlay"] [data-testid="drop-overlay-frame"]')`, "true");
    await Bun.write(new URL("../../../../.tmp/workbook-drop-overlay.png", import.meta.url), await view.screenshot({format: "png"}));
    expect(await view.evaluate(fire("drop", `[["notes.txt", "x"]]`))).toBe(true);
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-drop-overlay"]')`, "true");
    await waitForExpression(view, `document.querySelector('[role="alert"]')?.textContent?.includes('notes.txt could not be opened: this file type is not supported.')`, "true");
    expect(await view.evaluate(fire("drop", `[["notes.txt", "x"], ["sales.csv", "Item,Qty\\nTea,3"]]`))).toBe(true);
    await waitForExpression(view, `document.querySelector('[data-testid="delimited-import-destination"]')?.textContent`,
      "“sales” will be added as a new sheet in this workbook.");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-drop-info"]')?.textContent`,
      "“sales.csv” is ready to import. 1 other dropped file was not opened.");
  } catch (error) {
    await captureFailure(view, "smoke-workbook-file-drop");
    throw error;
  }
});
