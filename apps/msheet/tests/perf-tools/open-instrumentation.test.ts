import {readFileSync} from "node:fs";
import {resolve} from "node:path";
import ts from "typescript";
import {describe, expect, it} from "vitest";
import {instrumentOpenSource, openBenchmarkPlugin, openPhaseFunctions} from "./open-instrumentation";
import {installOpenBenchmark} from "./open-probe";

describe("bench-only opening instrumentation", () => {
  it("is absent from production, development and normal test modes", () => {
    expect(openBenchmarkPlugin("production")).toBeUndefined();
    expect(openBenchmarkPlugin("development")).toBeUndefined();
    expect(openBenchmarkPlugin("test")).toBeUndefined();
    expect(openBenchmarkPlugin("open-bench")?.name).toBe("bench-only-open-instrumentation");
  });

  it("matches every real preparation and phase boundary without instrumenting unrelated modules", () => {
    expect(openPhaseFunctions).toHaveLength(16);
    expect(openPhaseFunctions.map(([, name]) => name)).toEqual([
      "planWorkbookDocument", "planWorkbookImport", "planDecodeDocumentAuthored", "planReconstructDocumentResults",
      "planDocumentFormulaCalculation", "planWorkbookCandidate", "planExportWorkbookDocument", "validateWorkbookDocument",
      "gunzipNativeBytes", "decodeNativeDocumentV5", "encodeRuntimeMsheetFile", "encodeRuntimeMsheetReader",
      "prepareRuntimeXlsxWorkbook", "planMapDecodedXlsxWorkbook", "planMapRuntimeXlsxFormulas", "compareFormulaResults",
    ]);
    const root = resolve(import.meta.dirname, "../../../..");
    const transformed = openPhaseFunctions.map(([suffix]) => {
      const file = resolve(root, "packages", suffix);
      return instrumentOpenSource(readFileSync(file, "utf8"), file);
    });
    expect(transformed).toHaveLength(16);
    for (const source of transformed) expect(source).toContain("finally {globalThis.__msheetOpenBench.end(__openSpan);}");
    const adapter = resolve(root, "packages/msheet-format/src/runtime-msheet-adapter.ts");
    expect(instrumentOpenSource(readFileSync(adapter, "utf8"), adapter)).toContain('begin("parseNativeJson")');
    const host = resolve(root, "apps/msheet/src/browser-persistence/workbook-library-host.ts");
    expect(instrumentOpenSource(readFileSync(host, "utf8"), host)).toContain('begin("repository.create")');
    const calculation = resolve(root, "packages/workbook-runtime/src/features/calculation.ts");
    const source = instrumentOpenSource(readFileSync(calculation, "utf8"), calculation)!;
    expect(source).toContain('begin("dependencyIndex")');
    expect(source).toContain('begin("dependencyIndex");\n      yield* planPrepareCalculationMetadata(');
    expect(source).toContain('begin("formulaOrderAndEvaluation")');
    expect(source).toContain('begin("formulaOrdering")');
    expect(source).toContain('begin("formulaEvaluation")');
    expect(instrumentOpenSource("export const x = 1;", "/packages/core/src/index.ts")).toBeUndefined();
    expect(() => instrumentOpenSource("export const x = 1;", "/packages/workbook-runtime/src/prepare-workbook-document.ts")).toThrow("Missing open benchmark function: planWorkbookDocument");
  });

  it.each(["resolve", "reject"] as const)("times repository.create until it settles on %s", async outcome => {
    const phases: {phase: string; ended: boolean}[] = [];
    const probe = {begin(phase: string) {const span = {phase, ended: false}; phases.push(span); return span;},
      end(span: {ended: boolean}) {span.ended = true;}};
    let resolve!: (value: string) => void, reject!: (error: Error) => void;
    const pending = new Promise<string>((yes, no) => {resolve = yes; reject = no;});
    const source = `async function open() {let staged;
      const record = staged = await repository.create(imported.bytes, imported.name, file.name, file, link);
      return record;} return open;`;
    const instrumented = instrumentOpenSource(source, "/apps/msheet/src/browser-persistence/workbook-library-host.ts")!;
    const js = ts.transpileModule(instrumented, {compilerOptions: {target: ts.ScriptTarget.ES2022}}).outputText;
    const open = new Function("globalThis", "repository", "bytes", "imported", "file", "link", js)(
      {__msheetOpenBench: probe}, {create: (_bytes: Uint8Array, _name: string | null, _fileName: string, source: unknown) => {
        expect(source).toEqual({name: "fixture.xlsx", size: 3, lastModified: 1234}); return pending;
      }}, new Uint8Array(), {name: null, bytes: new Uint8Array()}, {name: "fixture.xlsx", size: 3, lastModified: 1234},
    ) as () => Promise<string>;
    const opening = open();
    expect(phases).toEqual([{phase: "repository.create", ended: false}]);
    if (outcome === "resolve") {resolve("stored fixture"); expect(await opening).toBe("stored fixture");}
    else {reject(Error("Storage failed")); await expect(opening).rejects.toThrow("Storage failed");}
    expect(phases).toEqual([{phase: "repository.create", ended: true}]);
  });

  it("separates ordering from evaluation while including argument construction and suspended work", () => {
    let now = 0;
    const phases: {phase: string; start: number; ms?: number}[] = [];
    const probe = {begin(phase: string) {const span = {phase, start: now}; phases.push(span); return span;},
      end(span: {start: number; ms?: number}) {span.ms = now - span.start;}};
    const source = `function* calculate() {
    const aliases = new Map(), projectedAliases = new Map();
    const { order } = yield* planFormulaOrder({
      locations: advance(4),
    });
    // The restart calculates only its scope; everything else dirty keeps what the first run left.
    for (const location of order) {advance(20); yield;}
    for (const key of new Set([...aliases.keys(), ...projectedAliases.keys()])) {}
      yield* planPrepareCalculationMetadata();
      const readIndex = yield* readIndexEditor.planFinish();
    return readIndex;
    } return calculate;`;
    const instrumented = instrumentOpenSource(source, "/packages/workbook-runtime/src/features/calculation.ts")!;
    const js = ts.transpileModule(instrumented, {compilerOptions: {target: ts.ScriptTarget.ES2022}}).outputText;
    const advance = (ms: number) => {now += ms; return [];};
    const calculate = new Function("globalThis", "advance", "planFormulaOrder", "planPrepareCalculationMetadata", "readIndexEditor", js)(
      {__msheetOpenBench: probe}, advance,
      function* () {advance(10); yield; advance(5); return {order: [1, 2]};},
      function* () {advance(7);}, {planFinish: function* () {advance(3); return "finished";}},
    ) as () => Generator<void, string>;
    const plan = calculate();
    expect(plan.next().done).toBe(false); expect(plan.next().done).toBe(false); expect(plan.next().done).toBe(false);
    expect(plan.next()).toEqual({done: true, value: "finished"});
    expect(phases).toEqual([
      {phase: "formulaOrderAndEvaluation", start: 0, ms: 59},
      {phase: "formulaOrdering", start: 0, ms: 19},
      {phase: "formulaEvaluation", start: 19, ms: 40},
      {phase: "dependencyIndex", start: 59, ms: 10},
    ]);
  });

  it("counts the shared sync/cooperative generator once per transaction and preserves returns, yields and failures", () => {
    let documentPreparations = 0;
    const phases: {phase: string; ended: boolean}[] = [];
    const probe = {begin(phase: string) {if (phase === "documentPreparation") documentPreparations++; const span = {phase, ended: false}; phases.push(span); return span;}, end(span: {ended: boolean}) {span.ended = true;}};
    const source = `function* planWorkbookDocument(input: number) {yield; if (input < 0) throw Error("invalid fixture"); return input + 1;}
      return {sync(input: number) {const plan = planWorkbookDocument(input); plan.next(); return plan.next().value;}, cooperative: planWorkbookDocument};`;
    const instrumented = instrumentOpenSource(source, "/packages/workbook-runtime/src/prepare-workbook-document.ts")!;
    const js = ts.transpileModule(instrumented, {compilerOptions: {target: ts.ScriptTarget.ES2022}}).outputText;
    const api = new Function("globalThis", js)({__msheetOpenBench: probe}) as {sync(input: number): number; cooperative(input: number): Generator};
    expect(api.sync(41)).toBe(42);
    const load = api.cooperative(7);
    expect(load.next()).toEqual({value: undefined, done: false});
    expect(load.next()).toEqual({value: 8, done: true});
    expect(() => api.sync(-1)).toThrow("invalid fixture");
    const cancelled = api.cooperative(9);
    cancelled.next();
    expect(cancelled.return(undefined)).toEqual({value: undefined, done: true});
    expect(documentPreparations).toBe(4);
    expect(phases).toEqual([
      {phase: "documentPreparation", ended: true}, {phase: "documentPreparation", ended: true}, {phase: "documentPreparation", ended: true},
      {phase: "documentPreparation", ended: true},
    ]);
  });

  it("publishes literal phase durations and counts, resets per open, and reports missing WebKit heap support", () => {
    let now = 0;
    const performance = {now: () => now, mark() {}, measure() {}, clearMarks() {}, clearMeasures() {}};
    const host: {__msheetOpenBench?: {start(): void; begin(phase: string): unknown; end(span: unknown): void; finish(): Record<string, unknown>}} = {};
    new Function("globalThis", "performance", "requestAnimationFrame", "PerformanceObserver", `(${installOpenBenchmark.toString()})();`)(host, performance, () => 0, undefined);
    const probe = host.__msheetOpenBench!;
    probe.start(); now = 10; const span = probe.begin("documentPreparation"); now = 40; probe.end(span); now = 45;
    const result = probe.finish();
    expect(result.totalMs).toBe(45);
    expect(result.documentPreparations).toBe(1);
    expect(result.importPreparations).toBe(0);
    expect(result.preparationTransactions).toBe(1);
    expect(result.phases).toEqual([{phase: "documentPreparation", id: "msheet:open:documentPreparation:0", started: 10, heapBefore: null, ms: 30, heapAfter: null}]);
    expect(result.sampledPeakJsHeapBytes).toBeNull();
    expect(result.heapSource).toBe("unavailable: WebKit exposes no JS heap API here");
    probe.start(); now = 50; const imported = probe.begin("importPreparation"); now = 60; probe.end(imported);
    const next = probe.finish();
    expect(next.documentPreparations).toBe(0);
    expect(next.importPreparations).toBe(1);
    expect(next.totalMs).toBe(15);
    expect(next.phases).toHaveLength(1);
  });

  it("samples heap at phase boundaries and records only long tasks within the open interval", () => {
    let now = 0, heap = 100;
    const queued: {startTime: number; duration: number}[] = [];
    class Observer {
      static supportedEntryTypes = ["longtask"];
      observe() {}
      takeRecords() {return queued.splice(0);}
    }
    const performance = {now: () => now, get memory() {return {usedJSHeapSize: heap};}, mark() {}, measure() {}, clearMarks() {}, clearMeasures() {}};
    const host: {__msheetOpenBench?: {start(): void; begin(phase: string): unknown; end(span: unknown): void; finish(): Record<string, unknown>}} = {};
    new Function("globalThis", "performance", "requestAnimationFrame", "PerformanceObserver", `(${installOpenBenchmark.toString()})();`)(host, performance, () => 0, Observer);
    now = 20; host.__msheetOpenBench!.start(); heap = 300;
    const span = host.__msheetOpenBench!.begin("decodeAuthored"); now = 120; heap = 200; host.__msheetOpenBench!.end(span);
    queued.push({startTime: 0, duration: 900}, {startTime: 25, duration: 80});
    const result = host.__msheetOpenBench!.finish();
    expect(result.sampledPeakJsHeapBytes).toBe(300);
    expect(result.longestMainThreadMs).toBe(80);
    expect(result.heapSource).toBe("performance.memory.usedJSHeapSize");
    expect(result.phases).toHaveLength(1);
  });

  it("reports the literal longest rAF gap when Long Tasks are unavailable", () => {
    let now = 0;
    const frames: (() => void)[] = [];
    const performance = {now: () => now, mark() {}, measure() {}, clearMarks() {}, clearMeasures() {}};
    const host: {__msheetOpenBench?: {start(): void; finish(): Record<string, unknown>}} = {};
    new Function("globalThis", "performance", "requestAnimationFrame", "PerformanceObserver", `(${installOpenBenchmark.toString()})();`)(host, performance, (callback: () => void) => {frames.push(callback);}, undefined);
    host.__msheetOpenBench!.start(); now = 16; frames.shift()!(); now = 100; frames.shift()!();
    const result = host.__msheetOpenBench!.finish();
    expect(result.longestMainThreadMs).toBe(84);
    expect(result.mainThreadSource).toBe("requestAnimationFrame gap (includes frame scheduling)");
    expect(result.phases).toEqual([]);
    expect(frames).toHaveLength(1);
  });

  it.each(["encodeRuntimeMsheetFile", "encodeRuntimeMsheetReader"])("keeps %s timing open until asynchronous compression settles", async name => {
    const phases: {phase: string; ended: boolean}[] = [];
    const probe = {begin(phase: string) {const span = {phase, ended: false}; phases.push(span); return span;}, end(span: {ended: boolean}) {span.ended = true;}};
    let complete!: (value: string) => void;
    const pending = new Promise<string>(resolve => {complete = resolve;});
    const source = `async function encodeRuntimeMsheetFile() {return pending;} async function encodeRuntimeMsheetReader() {return pending;} return ${name};`;
    const instrumented = instrumentOpenSource(source, "/packages/msheet-format/src/export-runtime-msheet.ts")!;
    const js = ts.transpileModule(instrumented, {compilerOptions: {target: ts.ScriptTarget.ES2022}}).outputText;
    const encode = new Function("globalThis", "pending", js)({__msheetOpenBench: probe}, pending) as () => Promise<string>;
    const encoded = encode();
    expect(phases).toEqual([{phase: "serializeAndGzip", ended: false}]);
    complete("encoded fixture");
    expect(await encoded).toBe("encoded fixture");
    expect(phases).toEqual([{phase: "serializeAndGzip", ended: true}]);
  });
});
