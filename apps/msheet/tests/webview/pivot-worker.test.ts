import {expect, test} from "bun:test";
import {currentWorkbookId, openPivotValueSettings, settleOpenedWorkbook} from "./workbook-test-controls";
import {origin, ROOT_DIR, waitForExpression} from "./harness";
import {resolve} from "node:path";

test("computes and reuses Pivot datasets through the standalone browser worker", async () => {
  await using view = new Bun.WebView({width: 600, height: 200, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/pivot-worker.html`);
  const serialized = await view.evaluate(`(async () => {
    const NativeWorker = window.Worker, workers = [], requests = [], responses = [];
    window.Worker = class extends NativeWorker {
      constructor(...args) {
        super(...args); workers.push(this);
        this.addEventListener('message', event => responses.push(event.data.response));
      }
      postMessage(message) { requests.push(message.request); super.postMessage(message); }
    };
    let timer;
    try {
      const {createPivotComputationWorkerExecutor} = await import('/src/workers/pivot-computation-worker-executor.ts');
      const executor = createPivotComputationWorkerExecutor(1);
      const input = {
        fields: [{id: 'region', name: 'Region'}, {id: 'sales', name: 'Sales'}],
        records: [{region: 'East', sales: {kind: 'number', value: 2}},
          {region: 'East', sales: {kind: 'number', value: 5}},
          {region: 'West', sales: {kind: 'number', value: 3}}],
        definition: {rowFieldIds: ['region'], columnFieldIds: [], filters: [],
          measures: [{id: 'sales-sum', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]},
      };
      const run = async () => {
        const firstExecution = executor.execute(input, {allocationLimit: 10000});
        const first = await firstExecution.result;
        const secondExecution = executor.execute(input, {allocationLimit: 10000});
        const second = await secondExecution.result;
        const limitedExecution = executor.execute(input, {allocationLimit: 0});
        let limitedError;
        try { await limitedExecution.result; } catch (error) { limitedError = error.name; }
        const recoveredExecution = executor.execute(input, {allocationLimit: 10000});
        const recovered = await recoveredExecution.result;
        const cells = output => output.result.cells.map(cell => ({role: cell.role,
          row: cell.coordinates.row.map(member => member.value), value: cell.value}));
        return {first: cells(first), second: cells(second), recovered: cells(recovered), sourceRecords: first.result.sourceRecordCount,
          limitedError, limitedAllocatedCells: limitedExecution.allocatedCells,
          allocatedCells: [firstExecution.allocatedCells, secondExecution.allocatedCells, recoveredExecution.allocatedCells],
          workerCount: workers.length, requestCount: requests.length, responseCount: responses.length,
          responsesOk: responses.every((response, index) => index === 2 ? !response.ok : response.ok),
          cachedRequest: requests[1]?.datasetIncluded === false,
          cachedOutput: responses[1]?.datasetOutputOmitted === true};
      };
      const result = await Promise.race([run(), new Promise((_, reject) => {
        timer = setTimeout(() => reject(new Error('Pivot worker timed out')), 10000);
      })]);
      document.querySelector('#status').textContent = 'Pivot worker completed and reused its dataset.';
      return JSON.stringify(result);
    } finally {
      clearTimeout(timer);
      for (const worker of workers) worker.terminate();
      window.Worker = NativeWorker;
    }
  })()`);
  const result = JSON.parse(String(serialized));
  expect(result).toMatchObject({workerCount: 1, requestCount: 4, responseCount: 4,
    responsesOk: true, cachedRequest: true, cachedOutput: true, sourceRecords: 3,
    limitedError: "PivotAllocationLimitError", limitedAllocatedCells: 0});
  expect(result.second).toEqual(result.first);
  expect(result.recovered).toEqual(result.first);
  for (const count of result.allocatedCells) {
    expect(count).toBeGreaterThan(0);
    expect(count).toBeLessThanOrEqual(10_000);
  }
  expect(result.first).toEqual(expect.arrayContaining([
    {role: "value", row: ["East"], value: {kind: "number", value: 7}},
    {role: "value", row: ["West"], value: {kind: "number", value: 3}},
    {role: "grandTotal", row: [], value: {kind: "number", value: 10}},
  ]));
}, 30_000);

test("the replacement app uses a fresh worker pool after opening another workbook", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin + "/");
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
  await view.evaluate(`(async () => {
    const NativeWorker = window.Worker;
    window.__workerLifecycle = {created: 0, terminated: 0, replies: 0};
    window.__nativeSaveLifecycle = {created: 0, terminated: 0, replies: 0};
    window.Worker = class extends NativeWorker {
      constructor(...args) {super(...args); this.pivotWorker = args[1]?.name === 'msheet-pivot-computation';
        this.nativeSaveWorker = args[1]?.name === 'msheet-native-export';
        if (this.nativeSaveWorker) {window.__nativeSaveLifecycle.created++;
          this.addEventListener('message', event => {if (event.data.status === 'exported') window.__nativeSaveLifecycle.replies++;});}
        if (!this.pivotWorker) return;
        window.__workerLifecycle.created++;
        this.addEventListener('message', event => {
          if (event.data.response?.ok) window.__workerLifecycle.replies++;
          if (window.__holdWorkerReply) {event.stopImmediatePropagation(); const handler = this.onmessage;
            window.__deliverLateWorkerReply = () => handler?.call(this, event);}
        });}
      terminate() {if (!this.closed) {this.closed = true;
        if (this.pivotWorker) window.__workerLifecycle.terminated++;
        if (this.nativeSaveWorker) window.__nativeSaveLifecycle.terminated++;} super.terminate();}
    };
    const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
    const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
    const seed = createWorkbookSession({rows: 20, cols: 10}, () => {});
    await seed.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [
      {row: 10, col: 0, input: 'Amount'}, {row: 11, col: 0, input: '3'}, {row: 12, col: 0, input: '7'}]});
    const created = await seed.execute({kind: 'pivot.create', name: 'Report', sheetId: 'sheet-1', anchor: {row: 0, col: 0},
      source: {kind: 'range', sheetId: 'sheet-1', range: {start: {row: 10, col: 0}, end: {row: 12, col: 0}}, fieldIds: ['amount']},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: 'sum', sourceFieldId: 'amount', caption: 'Sum', summarizeBy: 'sum'}]}});
    if (created.status !== 'committed') throw new Error(JSON.stringify(created));
    const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(seed.snapshot().workbook.document()); seed.dispose();
    window.__workerLifecycleFile = new File([bytes], 'Worker.msheet');
    window.__openWorkerWorkbook = () => {const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(window.__workerLifecycleFile); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));};
    window.__openWorkerWorkbook();
  })()`);
  const select = `[data-testid="workbook-pivot-measure-sum"] select`;
  const edit = async () => {
    await openPivotValueSettings(view, "sum");
    await view.evaluate(`(() => {const select = document.querySelector('${select}'); select.value = 'average'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `document.querySelector('${select}')?.value === 'average'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
  };
  await edit();
  expect(JSON.parse(String(await view.evaluate(`JSON.stringify(window.__workerLifecycle)`))))
    .toMatchObject({created: 1, terminated: 0, replies: 1});
  const opened = await currentWorkbookId(view);
  await view.evaluate(`window.__openWorkerWorkbook()`);
  // Worker.msheet is already saved in this browser: open the file again as its own workbook.
  await settleOpenedWorkbook(view, opened, {reopen: "Keep both"});
  await waitForExpression(view, `window.__workerLifecycle.terminated === 1`, "true");
  // The reopened workbook remounts the panel; its value field settings open from the chip again.
  await openPivotValueSettings(view, "sum");
  await waitForExpression(view, `document.querySelector('${select}')?.value === 'sum'`, "true");
  await edit();
  expect(JSON.parse(String(await view.evaluate(`JSON.stringify(window.__workerLifecycle)`))))
    .toMatchObject({created: 2, terminated: 1, replies: 2});
  await view.evaluate(`(() => {window.__holdWorkerReply = true; const select = document.querySelector('${select}');
    select.value = 'count'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-cancel-calculation"]') && !!window.__deliverLateWorkerReply`, "true");
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState`)).toBe("saving");
  expect(await view.evaluate(`(() => {const event = new Event('beforeunload', {cancelable: true}); window.dispatchEvent(event); return event.defaultPrevented;})()`)).toBe(true);
  await view.click('[data-testid="workbook-cancel-calculation"]');
  await waitForExpression(view, `!document.querySelector('[data-testid="workbook-cancel-calculation"]') && !document.querySelector('[role="alert"]')`, "true");
  // The click outside closed the value field settings popover; reopen it from the chip.
  await openPivotValueSettings(view, "sum");
  await waitForExpression(view, `document.querySelector('${select}')?.value === 'average'`, "true");
  await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState`, "saved");
  expect(await view.evaluate(`(() => {const event = new Event('beforeunload', {cancelable: true}); window.dispatchEvent(event); return event.defaultPrevented;})()`)).toBe(false);
  await view.evaluate(`(() => {window.__holdWorkerReply = false; window.__deliverLateWorkerReply();})()`);
  expect(await view.evaluate(`document.querySelector('${select}').value`)).toBe("average");
  expect(await view.evaluate(`window.__workerLifecycle.terminated`)).toBe(2);
  await view.evaluate(`(() => {const select = document.querySelector('${select}'); select.value = 'sum'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await waitForExpression(view, `document.querySelector('${select}')?.value === 'sum'
    && !document.querySelector('[data-testid="workbook-cancel-calculation"]') && !document.querySelector('[role="alert"]')`, "true");
  expect(await view.evaluate(`window.__workerLifecycle.created`)).toBe(3);
  await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
  const saves = JSON.parse(String(await view.evaluate(`JSON.stringify(window.__nativeSaveLifecycle)`)));
  expect(saves.created).toBe(1);
  expect(saves.replies).toBeGreaterThan(1);
  expect(saves.terminated).toBe(0);
}, 30_000);

test("runs replacement-session automatic refresh and history through the real browser worker", async () => {
  await using view = new Bun.WebView({width: 600, height: 200, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/pivot-worker.html`);
  const serialized = await view.evaluate(`(async () => {
    const NativeWorker = window.Worker, workers = [], requests = [], responses = [];
    window.Worker = class extends NativeWorker {
      constructor(...args) {super(...args); workers.push(this); this.addEventListener('message', event => responses.push(event.data.response));}
      postMessage(message) {requests.push(message.request); super.postMessage(message);}
    };
    let session, timer;
    try {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {createPivotComputationWorkerExecutor} = await import('/src/workers/pivot-computation-worker-executor.ts');
      session = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: createPivotComputationWorkerExecutor(1)}, error => {throw error;});
      const run = async () => {
        await session.execute({kind: 'sheet.create', name: 'Report'});
        await session.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [
          {row: 0, col: 0, input: 'Amount'}, {row: 1, col: 0, input: '3'}, {row: 2, col: 0, input: '7'}]});
        let publications = 0, revision = session.snapshot().workbook.revision;
        session.subscribe(snapshot => {if (snapshot.workbook.revision !== revision) {revision = snapshot.workbook.revision; publications++;}});
        const created = await session.execute({kind: 'pivot.create', name: 'Report', sheetId: 'sheet-2', anchor: {row: 0, col: 0},
          source: {kind: 'range', sheetId: 'sheet-1', range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ['amount'], refreshPolicy: 'onSourceChange'},
          definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: 'sum', sourceFieldId: 'amount', caption: 'Sum', summarizeBy: 'sum'}]}});
        const sibling = await session.execute({kind: 'pivot.create', name: 'Sibling', sheetId: 'sheet-2', anchor: {row: 8, col: 0},
          source: {kind: 'existing', sourceId: 'pivot-source-1'},
          definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: 'sum', sourceFieldId: 'amount', caption: 'Sibling sum', summarizeBy: 'sum'}]}});
        const before = session.snapshot(), beforeDocument = JSON.stringify(before.workbook.document());
        const editRequestStart = requests.length, previousDataset = requests.at(-1).datasetId;
        const edited = await session.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 1, col: 0, input: '13'}]});
        const editRequests = requests.slice(editRequestStart);
        const after = session.snapshot(), afterDocument = JSON.stringify(after.workbook.document());
        const values = snapshot => snapshot.workbook.cells('sheet-2', {start: {row: 0, col: 0}, end: {row: 4, col: 4}}).map(entry => entry.cell.value);
        await session.undo(); const restoredBefore = JSON.stringify(session.snapshot().workbook.document()) === beforeDocument;
        await session.redo(); const restoredAfter = JSON.stringify(session.snapshot().workbook.document()) === afterDocument;
        const result = {created: created.status, sibling: sibling.status, edited: edited.status, before: values(before), after: values(after),
          reusedDataset: editRequests.some(request => request.datasetIncluded === false),
          changedDataset: editRequests[0].datasetId !== previousDataset,
          restoredBefore, restoredAfter, publications, workerCount: workers.length, requestCount: requests.length,
          responseCount: responses.length, bounded: requests.every(request => Number.isSafeInteger(request.allocationLimit)),
          allWorkerResponsesOk: responses.every(response => response.ok)};
        session.dispose();
        document.querySelector('#status').textContent = 'Replacement session refreshed and restored through the browser worker.';
        return result;
      };
      return JSON.stringify(await Promise.race([run(), new Promise((_, reject) => {timer = setTimeout(() => reject(new Error('Replacement worker timed out')), 15000);})]));
    } finally {clearTimeout(timer); session?.dispose(); for (const worker of workers) worker.terminate(); window.Worker = NativeWorker;}
  })()`);
  const result = JSON.parse(String(serialized));
  expect(result).toMatchObject({created: "committed", sibling: "committed", edited: "committed", restoredBefore: true, restoredAfter: true,
    reusedDataset: true, changedDataset: true,
    publications: 5, workerCount: 1, bounded: true, allWorkerResponsesOk: true});
  expect(result.requestCount).toBeGreaterThanOrEqual(2);
  expect(result.responseCount).toBe(result.requestCount);
  expect(result.before).toContainEqual({kind: "number", value: 10});
  expect(result.after).toContainEqual({kind: "number", value: 20});
}, 30_000);

test.each(["refresh", "definition", "slicer"] as const)("re-prepares a session %s after an edit without repeating real worker computation", async kind => {
  await using view = new Bun.WebView({width: 600, height: 200, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/pivot-worker.html`);
  const serialized = await view.evaluate(`(async () => {
    const NativeWorker = window.Worker, workers = [], requests = [], replies = [];
    window.Worker = class extends NativeWorker {
      constructor(...args) {super(...args); workers.push(this); this.addEventListener('message', event => replies.push(event.data.response));}
      postMessage(message) {requests.push(message.request); super.postMessage(message);}
    };
    let session, pool, timer, hold = false;
    const releases = [];
    try {
      const {createWorkbookSession, loadWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {createPivotComputationWorkerExecutor} = await import('/src/workers/pivot-computation-worker-executor.ts');
      pool = createPivotComputationWorkerExecutor(1);
      const executor = {acceptsImmutableDataset: true, execute(input, options) {
        const execution = pool.execute(input, options);
        const gate = hold ? new Promise(resolve => releases.push(resolve)) : Promise.resolve();
        return {result: Promise.all([execution.result, gate]).then(([output]) => output),
          get allocatedCells() {return execution.allocatedCells;}, cancel() {execution.cancel();}};
      }};
      session = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: executor}, error => {throw error;});
      const run = async () => {
        await session.execute({kind: 'sheet.create', name: 'Report'});
        await session.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [
          {row: 0, col: 0, input: 'Amount'}, {row: 1, col: 0, input: '3'}, {row: 2, col: 0, input: '7'}]});
        const created = await session.execute({kind: 'pivot.create', name: 'Report', sheetId: 'sheet-2', anchor: {row: 0, col: 0},
          source: {kind: 'range', sheetId: 'sheet-1', range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ['amount'], refreshPolicy: 'manual'},
          definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: 'sum', sourceFieldId: 'amount', caption: 'Sum', summarizeBy: 'sum'}]}});
        if (${JSON.stringify(kind)} === 'slicer') await session.execute({kind: 'slicer.create', definition: {
          sheetId: 'sheet-1', name: 'Amounts', zIndex: 0, anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
          slicer: {sourceId: 'pivot-source-1', fieldId: 'amount', pivotTableIds: ['pivot-1']}}});
        hold = true;
        const pending = session.execute(${JSON.stringify(kind)} === 'refresh' ? {kind: 'pivot.refresh', pivotIds: ['pivot-1']}
          : ${JSON.stringify(kind)} === 'definition' ? {kind: 'session.patchPivotPresentation', pivotId: 'pivot-1', sheetId: 'sheet-2', expectedRevision: session.snapshot().workbook.revision, patch: {grandTotalMode: 'off'}}
          : {kind: 'session.selectSlicerMembers', objectId: 'object-1', sheetId: 'sheet-1', expectedRevision: session.snapshot().workbook.revision, selection: {kind: 'replace', keys: ['number:3']}});
        while (!releases.length) await new Promise(resolve => setTimeout(resolve, 1));
        const edited = await session.execute(${JSON.stringify(kind)} === 'refresh' ? {kind: 'sheet.setGridlines', sheetId: 'sheet-1', visible: false}
          : {kind: 'cells.write', sheetId: 'sheet-1', writes: [{row: 1, col: 0, input: '33'}]});
        const beforeRefresh = session.snapshot().workbook, before = JSON.stringify(beforeRefresh.document());
        hold = false; releases[0]();
        const refreshed = await pending;
        if (refreshed.status !== 'committed') throw new Error(JSON.stringify(refreshed));
        const after = JSON.stringify(session.snapshot().workbook.document());
        const values = session.snapshot().workbook.cells('sheet-2', {start: {row: 0, col: 0}, end: {row: 4, col: 4}}).map(entry => entry.cell.value);
        const loaded = loadWorkbookSession(JSON.parse(after), {}, error => {throw error;});
        await session.undo(); const undo = JSON.stringify(session.snapshot().workbook.document()) === before;
        await session.redo(); const redo = JSON.stringify(session.snapshot().workbook.document()) === after;
        return {created: created.status, edited: edited.status, refreshed: refreshed.status, loaded: loaded.status, undo, redo, values,
          latestBase: refreshed.commit.before === beforeRefresh, gridlines: session.snapshot().workbook.document().sheets['sheet-1'].showGridlines,
          sourceInput: session.snapshot().workbook.cell('sheet-1', {row: 1, col: 0}).input,
          workers: workers.length, requests: requests.length, replies: replies.length, ok: replies.every(reply => reply.ok)};
      };
      return JSON.stringify(await Promise.race([run(), new Promise((_, reject) => {timer = setTimeout(() => reject(new Error('Refresh re-preparation timed out')), 15000);})]));
    } finally {clearTimeout(timer); session?.dispose(); pool?.dispose(); for (const worker of workers) worker.terminate(); window.Worker = NativeWorker;}
  })()`);
  const result = JSON.parse(String(serialized));
  expect(result).toMatchObject({created: "committed", edited: "committed", refreshed: "committed", loaded: "loaded",
    undo: true, redo: true, latestBase: true, gridlines: kind === "refresh" ? false : true, sourceInput: kind === "refresh" ? "3" : "33", workers: 1, requests: 2, replies: 2, ok: true});
  expect(result.values).toContainEqual({kind: "number", value: kind === "slicer" ? 3 : 10});
}, 30_000);

test("preserves and commits an editor draft when real worker calculations finish out of order", async () => {
  await using view = new Bun.WebView({width: 600, height: 200, dataStore: "ephemeral"});
  await view.navigate(`${origin}/tests/webview/fixtures/pivot-worker.html`);
  const serialized = await view.evaluate(`(async () => {
    let session, pool, timer, hold = false, calls = 0;
    const releases = [];
    try {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {createPivotComputationWorkerExecutor} = await import('/src/workers/pivot-computation-worker-executor.ts');
      pool = createPivotComputationWorkerExecutor(1);
      const executor = {acceptsImmutableDataset: true, execute(input, options) {
        calls++;
        const execution = pool.execute(input, options);
        const gate = hold ? new Promise(resolve => releases.push(resolve)) : Promise.resolve();
        return {result: Promise.all([execution.result, gate]).then(([output]) => output),
          get allocatedCells() {return execution.allocatedCells;}, cancel() {execution.cancel();}};
      }};
      session = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: executor}, error => {throw error;});
      const run = async () => {
        await session.execute({kind: 'sheet.create', name: 'Report'});
        await session.execute({kind: 'cells.write', sheetId: 'sheet-1', writes: [
          {row: 0, col: 0, input: 'Amount'}, {row: 1, col: 0, input: '3'},
          {row: 0, col: 2, input: 'Amount'}, {row: 1, col: 2, input: '5'}]});
        const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: 'sum', sourceFieldId: 'amount', caption: 'Sum', summarizeBy: 'sum'}]};
        for (const [col, row, refreshPolicy] of [[0, 0, 'manual'], [2, 8, 'onSourceChange']])
          await session.execute({kind: 'pivot.create', name: 'Report ' + col, sheetId: 'sheet-2', anchor: {row, col: 0}, definition,
            source: {kind: 'range', sheetId: 'sheet-1', range: {start: {row: 0, col}, end: {row: 1, col}}, fieldIds: ['amount'], refreshPolicy}});
        await session.clearHistory();
        hold = true;
        const refresh = session.execute({kind: 'pivot.refresh', pivotIds: ['pivot-1']});
        while (releases.length < 1) await new Promise(resolve => setTimeout(resolve, 1));
        await session.selectCell('sheet-1', {row: 1, col: 2}); session.beginEdit(); session.setEditInput('30');
        const edit = session.commitEdit();
        while (releases.length < 2) await new Promise(resolve => setTimeout(resolve, 1));
        releases[0](); const refreshed = await refresh;
        const keptDraft = session.snapshot().editing !== null;
        const beforeEdit = JSON.stringify(session.snapshot().workbook.document());
        hold = false; releases[1](); const edited = await edit;
        const afterEdit = JSON.stringify(session.snapshot().workbook.document());
        const input = session.snapshot().workbook.cell('sheet-1', {row: 1, col: 2}).input;
        const values = session.snapshot().workbook.cells('sheet-2', {start: {row: 8, col: 0}, end: {row: 12, col: 4}}).map(entry => entry.cell.value);
        const closedDraft = session.snapshot().editing === null, history = session.snapshot().history;
        await session.undo(); const undo = JSON.stringify(session.snapshot().workbook.document()) === beforeEdit;
        await session.redo(); const redo = JSON.stringify(session.snapshot().workbook.document()) === afterEdit;
        return {refreshed: refreshed.status, edited: edited.status, keptDraft, closedDraft, input, values, history, undo, redo, calls};
      };
      return JSON.stringify(await Promise.race([run(), new Promise((_, reject) => {timer = setTimeout(() => reject(new Error('Overlapping editor calculation timed out')), 15000);})]));
    } finally {clearTimeout(timer); session?.dispose(); pool?.dispose();}
  })()`);
  const result = JSON.parse(String(serialized));
  expect(result).toMatchObject({refreshed: "committed", edited: "committed", keptDraft: true, closedDraft: true,
    input: "30", history: {undoDepth: 2, redoDepth: 0}, undo: true, redo: true, calls: 4});
  expect(result.values).toContainEqual({kind: "number", value: 30});
}, 30_000);
