import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeMsheetAdapterOptions, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import type {BrowserPersistenceBackend} from "./backend";
import type {PivotComputationExecutor} from "@msheet/pivot";
import {captureWorkbookFormulaFunctionPacks, captureWorkbookNumericBackend, type WorkbookPreparationScheduler, type WorkbookRuntimeOptions} from "@msheet/workbook-runtime";

export type WorkbookPersistenceState = "idle" | "saving" | "saved" | "error";

/** Load before exposing a writable session. Read/validation failures must never
 * turn an existing record into an autosaved blank workbook. */
export async function openPersistedWorkbookSession(options: {
  backend: BrowserPersistenceBackend;
  runtime: RuntimeMsheetAdapterOptions & Pick<WorkbookRuntimeOptions, "rows" | "cols">;
  /** Trusted host serializer with the same format/function/limit policy as runtime. */
  exportDocument?: (document: RuntimeWorkbookDocument) => Promise<Uint8Array>;
  /** Defer snapshot materialization; return cancellation for the host's pending job. */
  scheduleSave?: (save: () => void) => (() => void) | void;
  createPivotExecutor?: () => PivotComputationExecutor & {dispose(): void};
  createPreparationScheduler?: () => WorkbookPreparationScheduler;
  /** Host task boundaries for retained-document materialization during saves. */
  scheduleDocumentPreparation?: WorkbookPreparationScheduler;
  onError: (error: unknown) => void;
  onState: (state: WorkbookPersistenceState) => void;
}) {
  const {backend, onError, onState} = options;
  // Capture once, before storage yields. Every replacement and the serializer
  // must use the same host formula and numeric environment as the first session.
  const runtime = {...options.runtime, formulaFunctionPacks: undefined,
    capturedFormulaFunctionPacks: options.runtime.capturedFormulaFunctionPacks
      ?? (options.runtime.formulaFunctionPacks === undefined ? undefined : captureWorkbookFormulaFunctionPacks(options.runtime.formulaFunctionPacks)),
    numericBackend: options.runtime.numericBackend === undefined ? undefined : captureWorkbookNumericBackend(options.runtime.numericBackend),
    calculationLimits: options.runtime.calculationLimits === undefined ? undefined : {...options.runtime.calculationLimits}};
  const adapter = new RuntimeMsheetFormatAdapter({...runtime, resultAgreement: "recompute"});
  const raw = await backend.load();
  const openSession = (document?: RuntimeWorkbookDocument) => {
    const executor = options.createPivotExecutor?.();
    const disposeExecutor = () => {
      try {executor?.dispose();}
      catch (error) {try {onError(error);} catch { /* Cleanup must not break ownership transfer. */ }}
    };
    try {
      // Opening recomputes silently (owner decision): the stored results may differ
      // from the current engine's, and opening neither saves nor marks modified.
      const settings = {...runtime, pivotComputationExecutor: executor,
        preparationScheduler: options.createPreparationScheduler?.()};
      const loaded = document === undefined ? {status: "loaded" as const, session: createWorkbookSession(settings, onError)}
        : loadWorkbookSession(document, {...settings, resultAgreement: "recompute"}, onError);
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      return {session: loaded.session, dispose() {try {loaded.session.dispose();} finally {disposeExecutor();}}};
    } catch (error) {disposeExecutor(); throw error;}
  };
  let owned = openSession(raw === null ? undefined : (await adapter.import(new TextEncoder().encode(raw))).document);
  let session = owned.session;
  let observedRevision = session.snapshot().workbook.revision;
  let pending: ReturnType<WorkbookSession["snapshot"]>["workbook"] | null = null;
  let running: Promise<void> | null = null;
  let scheduled: {cancel?: () => void} | null = null;
  let disposed = false;
  let state: WorkbookPersistenceState = "idle";
  let reportedState: WorkbookPersistenceState | undefined;
  const reportError = (error: unknown) => {
    if (!disposed) {try {onError(error);} catch { /* Host reporting cannot stop the save queue. */ }}
  };
  const reportState = (next: WorkbookPersistenceState) => {
    state = next;
    // A saved previous revision does not mean a newly submitted command is safe
    // to abandon. Keep errors visible; cancellation restores the prior save state.
    const visible = next !== "error" && session.snapshot().pendingCommandCount > 0 ? "saving" : next;
    if (!disposed && reportedState !== visible) {
      reportedState = visible;
      try {onState(visible);} catch (error) {reportError(error);}
    }
  };
  const pump = (): void => {
    if (running || !pending) return;
    running = (async () => {
      while (pending) {
        const snapshot = pending;
        pending = null;
        try {
          const schedule = options.scheduleDocumentPreparation;
          const document = schedule ? await snapshot.documentAsync(schedule) : snapshot.document();
          if (pending) continue;
          const bytes = options.exportDocument ? await options.exportDocument(document) : (await adapter.export(document)).bytes;
          // A newer commit can supersede serialization, but writes already in
          // progress must settle before the next write starts.
          if (pending) continue;
          await backend.save(new TextDecoder().decode(bytes), snapshot.settings.workbookName ?? undefined);
          if (!pending) reportState("saved");
        } catch (error) {
          if (!pending) reportState("error");
          reportError(error);
        }
      }
    })().finally(() => {running = null; if (pending) pump();});
  };
  const schedulePump = () => {
    if (running || scheduled || !pending) return;
    if (!options.scheduleSave) {pump(); return;}
    const job: {cancel?: () => void} = {};
    scheduled = job;
    try {
      const cancel = options.scheduleSave(() => {
        if (scheduled !== job) return;
        scheduled = null; pump();
      });
      if (typeof cancel === "function") job.cancel = cancel;
    } catch (error) {
      if (scheduled === job) scheduled = null;
      reportError(error); pump();
    }
  };
  const flushScheduled = () => {
    const job = scheduled;
    scheduled = null;
    try {job?.cancel?.();} catch (error) {reportError(error);}
    pump();
  };
  const observe = () => session.subscribe(snapshot => {
    if (snapshot.workbook.revision === observedRevision) {reportState(state); return;}
    observedRevision = snapshot.workbook.revision;
    pending = snapshot.workbook;
    reportState("saving"); schedulePump();
  });
  let unsubscribe = observe();
  reportState(raw === null ? "idle" : "saved");
  const replaceOwned = (loaded: ReturnType<typeof openSession>) => {
    const previous = owned;
    unsubscribe(); owned = loaded; session = owned.session;
    observedRevision = session.snapshot().workbook.revision;
    unsubscribe = observe();
    pending = session.snapshot().workbook;
    previous.dispose();
    reportState("saving"); schedulePump();
    return session;
  };
  return {
    get session() {return session;},
    get state() {return state;},
    /** Validate first, then switch ownership in one synchronous host operation.
     * The existing save pump serializes old in-flight writes before this version. */
    replaceDocument(document: RuntimeWorkbookDocument): WorkbookSession {
      if (disposed) throw new Error("Workbook persistence is disposed.");
      if (document === undefined) throw new TypeError("Expected a workbook document.");
      return replaceOwned(openSession(document));
    },
    createNewWorkbook(): WorkbookSession {
      if (disposed) throw new Error("Workbook persistence is disposed.");
      return replaceOwned(openSession());
    },
    retry(): void {
      if (disposed || state !== "error") return;
      pending = session.snapshot().workbook;
      reportState("saving"); schedulePump();
    },
    async flush(): Promise<void> {flushScheduled(); while (running) await running;},
    /** Stop observing, but let captured committed work finish saving. */
    dispose(): void {if (disposed) return; disposed = true; unsubscribe(); flushScheduled(); owned.dispose();},
  };
}
