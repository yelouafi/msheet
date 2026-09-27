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
export async function exerciseIndexedDbReopen(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  await ui.goTo("A1"); await ui.paste("before reconnect\tkeep me");
  expect((await ui.cell(0, 0))?.input).toBe("before reconnect");
  await view.evaluate(`new Promise((resolve, reject) => {
    const request = indexedDB.deleteDatabase('msheet-persistence');
    request.onsuccess = () => resolve(true);
    request.onerror = () => reject(request.error);
    request.onblocked = () => reject(new Error('App did not close its old IndexedDB connection'));
  })`);
  await ui.goTo("A1"); await ui.paste("after reconnect");
  await ui.value("after reconnect");
  expect((await ui.cell(0, 0))?.input).toBe("after reconnect");
  expect((await ui.cell(0, 1))?.input).toBe("keep me");
  const reopened = await openWorkbookBrowser(view, origin);
  await reopened.goTo("A1"); await reopened.value("after reconnect");
  await reopened.goTo("B1"); await reopened.value("keep me");
}
