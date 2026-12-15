import {expect} from "bun:test";
import {openWorkbookBrowser} from "./workbook-browser";

/** Public browser worker instrumentation counts serialization work without reading app state. */
export async function exerciseRepeatedAutosave(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await view.evaluate(`(() => {
    const NativeWorker = window.Worker;
    const counts = window.__nativeSaveCounts = {started: 0, posted: 0, completed: 0, terminated: 0, errors: 0};
    window.Worker = class extends NativeWorker {
      constructor(...args) {
        super(...args); this.nativeSave = args[1]?.name === 'msheet-native-export';
        if (this.nativeSave) {counts.started++; this.addEventListener('message', event => {
          if (event.data?.status === 'exported') counts.completed++; else counts.errors++;
        }); this.addEventListener('error', () => counts.errors++);}
      }
      postMessage(...args) {if (this.nativeSave) counts.posted++; return super.postMessage(...args);}
      terminate() {if (this.nativeSave) counts.terminated++; return super.terminate();}
    };
  })()`);
  for (let value = 1; value <= 150; value++) {await ui.goTo("A1"); await ui.paste(String(value));}
  expect(await view.evaluate("window.__nativeSaveCounts")).toEqual({started: 1, posted: 150, completed: 150, terminated: 0, errors: 0});
  expect((await ui.cell(0, 0))?.value).toEqual({kind: "number", value: 150});
  const reloaded = await openWorkbookBrowser(view, origin); await reloaded.goTo("A1"); await reloaded.value("150");
}

/** An isolated database deletion delivers a real versionchange to the app's connection. */
export async function exerciseDeletedLibrary(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await ui.goTo("A1"); await ui.paste("before reconnect\tkeep me");
  expect((await ui.cell(0, 0))?.input).toBe("before reconnect");
  await view.evaluate(`new Promise((resolve, reject) => {
    const request = indexedDB.deleteDatabase('msheet-workbook-library');
    request.onsuccess = () => resolve(true);
    request.onerror = () => reject(request.error);
    request.onblocked = () => reject(new Error('App did not close its old IndexedDB connection'));
  })`);
  await ui.goTo("A1");
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', 'after deletion');
    grid.dispatchEvent(new ClipboardEvent('paste', {clipboardData: data, bubbles: true, cancelable: true}));})()`);
  await ui.wait(`Array.from(document.querySelectorAll('button')).some(button => button.textContent === 'Retry save')`);
  await ui.value("after deletion");
  await ui.goTo("B1"); await ui.value("keep me");
  // A missing library record is an error, rather than permission to resurrect it.
  const reopened = await openWorkbookBrowser(view, origin);
  await reopened.goTo("A1"); await reopened.value("");
  await reopened.goTo("B1"); await reopened.value("");
}
