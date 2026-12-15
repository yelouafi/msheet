import {expect, test} from "bun:test";
import {origin, ROOT_DIR} from "./harness";
import {resolve} from "node:path";

test("exports native autosaves through a real worker while the browser event loop keeps running", async () => {
  await using view = new Bun.WebView({width: 600, height: 200, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/pivot-worker.html`);
  const result = JSON.parse(String(await view.evaluate(`(async () => {
    const {createWorkbookRuntime} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/workbook-runtime/src/index.ts');
    const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
    const {createNativeWorkbookExporter} = await import('/src/workers/native-export-worker.ts');
    const runtime = createWorkbookRuntime({rows: 10010, cols: 10}, () => {});
    const commit = async command => {const outcome = await runtime.execute(command); if (outcome.status !== 'committed') throw Error(JSON.stringify(outcome));};
    await commit({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 0, col: 0, input: 'Amount'},
      ...Array.from({length: 10000}, (_, i) => ({row: i + 1, col: 0, input: String(i + 1)}))]});
    await commit({kind: 'pivot.create', name: 'Summary', sheetId: 'sheet-1', anchor: {row: 0, col: 4},
      source: {kind: 'range', sheetId: 'sheet-1', range: {start: {row: 0, col: 0}, end: {row: 10000, col: 0}}, fieldIds: ['amount']},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: 'sum', sourceFieldId: 'amount', caption: 'Sum', summarizeBy: 'sum'}]}});
    const document = runtime.snapshot().document(), NativeWorker = window.Worker;
    let created = 0, terminated = 0, replies = 0, ticks = 0;
    window.Worker = class extends NativeWorker {
      constructor(...args) {super(...args); created++; this.addEventListener('message', () => replies++);}
      terminate() {terminated++; super.terminate();}
    };
    const timer = setInterval(() => ticks++, 5), exporter = createNativeWorkbookExporter();
    try {
      const start = performance.now(), pending = exporter.exportDocument(document), dispatchMs = performance.now() - start;
      const bytes = await pending, elapsedMs = performance.now() - start;
      clearInterval(timer);
      const imported = await new RuntimeMsheetFormatAdapter({}).import(bytes);
      // Normalize key order because reconstruction can reorder object properties.
      const stable = value => Array.isArray(value) ? value.map(stable) : value && typeof value === 'object'
        ? Object.fromEntries(Object.keys(value).sort().map(key => [key, stable(value[key])])) : value;
      let rejected = false;
      const repliesBeforeInvalid = replies;
      try {await exporter.exportDocument({...document, sheets: null});} catch {rejected = true;}
      // Captured external documents are validated before worker submission.
      const rejectedBeforeWorker = replies === repliesBeforeInvalid;
      const retry = await exporter.exportDocument(document); exporter.dispose();
      return JSON.stringify({created, terminated, replies, ticks, dispatchMs, elapsedMs, rejected, rejectedBeforeWorker,
        retryEqual: JSON.stringify(stable((await new RuntimeMsheetFormatAdapter({}).import(retry)).document)) === JSON.stringify(stable(imported.document)),
        equal: JSON.stringify(stable(imported.document)) === JSON.stringify(stable(document))});
    } finally {exporter.dispose(); clearInterval(timer); window.Worker = NativeWorker; runtime.dispose();}
  })()`)));
  expect(result).toMatchObject({created: 1, terminated: 1, replies: 2, rejected: true, rejectedBeforeWorker: true, equal: true, retryEqual: true});
  expect(result.ticks).toBeGreaterThan(1);
  console.log("Native worker export:", result);
}, 60_000);
