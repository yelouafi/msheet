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
