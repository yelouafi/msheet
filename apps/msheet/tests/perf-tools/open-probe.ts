// Serialized into the benchmark HTML before the compiled app starts. Keep this
// function self-contained: no imports or captured module values in its body.
export function installOpenBenchmark() {
  type Span = {phase: string; id: string; started: number; heapBefore: number | null};
  const host = globalThis as typeof globalThis & {__msheetOpenBench?: unknown};
  const memory = () => (performance as Performance & {memory?: {usedJSHeapSize: number}}).memory?.usedJSHeapSize ?? null;
  let started = 0, serial = 0, maxGap = 0, lastFrame = performance.now(), peak: number | null = null;
  let documentPreparations = 0, importPreparations = 0;
  let phases: (Span & {ms: number; heapAfter: number | null})[] = [];
  let tasks: PerformanceEntry[] = [];
  let observer: PerformanceObserver | undefined;
  if (typeof PerformanceObserver !== "undefined" && PerformanceObserver.supportedEntryTypes?.includes("longtask")) {
    observer = new PerformanceObserver(list => {tasks.push(...list.getEntries());});
    observer.observe({entryTypes: ["longtask"]});
  }
  const sample = () => {const bytes = memory(); if (bytes !== null) peak = Math.max(peak ?? 0, bytes); return bytes;};
  const frame = () => {const now = performance.now(); maxGap = Math.max(maxGap, now - lastFrame); lastFrame = now; sample(); requestAnimationFrame(frame);};
  requestAnimationFrame(frame);
  host.__msheetOpenBench = {
    start() {
      started = performance.now(); lastFrame = started; maxGap = 0; peak = null;
      documentPreparations = 0; importPreparations = 0; phases = []; tasks = [];
      observer?.takeRecords(); performance.clearMarks(); performance.clearMeasures(); sample();
    },
    begin(phase: string): Span {
      if (phase === "documentPreparation") documentPreparations++;
      if (phase === "importPreparation") importPreparations++;
      const span = {phase, id: `msheet:open:${phase}:${serial++}`, started: performance.now(), heapBefore: sample()};
      performance.mark(span.id); return span;
    },
    end(span: Span) {
      const ended = performance.now(), heapAfter = sample();
      performance.mark(span.id + ":end"); performance.measure(span.id, span.id, span.id + ":end");
      phases.push({...span, ms: ended - span.started, heapAfter});
    },
    finish() {
      const ended = performance.now(); sample(); tasks.push(...(observer?.takeRecords() ?? []));
      const relevant = tasks.filter(task => task.startTime >= started && task.startTime < ended);
      return {totalMs: ended - started, documentPreparations, importPreparations,
        preparationTransactions: documentPreparations + importPreparations,
        longestMainThreadMs: observer ? Math.max(0, ...relevant.map(task => task.duration)) : maxGap,
        mainThreadSource: observer ? "PerformanceObserver longtask (50ms threshold)" : "requestAnimationFrame gap (includes frame scheduling)",
        sampledPeakJsHeapBytes: peak, heapSource: peak === null ? "unavailable: WebKit exposes no JS heap API here" : "performance.memory.usedJSHeapSize",
        phases, phaseTiming: "inclusive wall ms; nested phases overlap; cooperative spans include scheduler waits",
        heapSampling: "rAF and phase boundaries; synchronous internal peaks may be missed; main isolate only"};
    },
  };
  sample();
}
