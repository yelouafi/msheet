import type {RuntimeXlsxImportOptions} from "@msheet/workbook-xlsx/runtime";
import {createWorkbookSession, loadWorkbookSession, loadPreparedWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeMsheetAdapterOptions, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import type {BrowserPersistenceBackend} from "./backend";
import type {PivotComputationExecutor} from "@msheet/pivot";
import {captureWorkbookFormulaFunctionPacks, captureWorkbookNumericBackend, type WorkbookOpenCheckpoints, type PreparedWorkbookLoad, type WorkbookPreparationScheduler, type WorkbookRuntimeOptions} from "@msheet/workbook-runtime";

export type WorkbookPersistenceState = "idle" | "saving" | "saved" | "error";

/** Load before exposing a writable session. Read/validation failures must never
 * turn an existing record into an autosaved blank workbook. */
export interface WorkbookPersistenceOptions {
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
}

export async function openPersistedWorkbookSession(options: WorkbookPersistenceOptions) {
  return createWorkbookSessionPersistence(options).open(options.backend, options.onState);
}

/** A host's persistence policy is captured before file or storage I/O. Prepared
 * imports expose a bound open operation, so callers cannot pair their state
 * with a different formula environment or autosave serializer. */
export function createWorkbookSessionPersistence(options: Omit<WorkbookPersistenceOptions, "backend" | "onState">) {
  const {onError} = options;
  // Capture once, before storage yields. Every replacement and the serializer
  // must use the same host formula and numeric environment as the first session.
  const runtime = Object.freeze({...options.runtime, formulaFunctionPacks: undefined,
    capturedFormulaFunctionPacks: options.runtime.capturedFormulaFunctionPacks
      ?? (options.runtime.formulaFunctionPacks === undefined ? undefined : captureWorkbookFormulaFunctionPacks(options.runtime.formulaFunctionPacks)),
    numericBackend: options.runtime.numericBackend === undefined ? undefined : captureWorkbookNumericBackend(options.runtime.numericBackend),
    calculationLimits: options.runtime.calculationLimits === undefined ? undefined : Object.freeze({...options.runtime.calculationLimits})});
  const adapter = new RuntimeMsheetFormatAdapter({...runtime, resultAgreement: "recompute"});
  const openSession = (input?: {document: RuntimeWorkbookDocument} | {prepared: PreparedWorkbookLoad}, navigation?: unknown) => {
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
      const loaded = input === undefined ? {status: "loaded" as const, session: createWorkbookSession(settings, onError, navigation)}
        : "prepared" in input ? loadPreparedWorkbookSession(input.prepared, settings, onError, navigation)
        : loadWorkbookSession(input.document, {...settings, resultAgreement: "recompute"}, onError, navigation);
      if (loaded.status !== "loaded") throw Object.assign(new Error(loaded.message), {code: loaded.code});
      return {session: loaded.session, dispose() {try {loaded.session.dispose();} finally {disposeExecutor();}}};
    } catch (error) {disposeExecutor(); throw error;}
  };
  return Object.freeze({
    runtime,
    async open(backend: BrowserPersistenceBackend, onState: WorkbookPersistenceOptions["onState"], navigation?: unknown) {
      const raw = await backend.load();
      const input = raw === null ? undefined : {prepared: (await adapter.prepareImport(raw)).prepared};
      return connect(backend, onState, openSession(input, navigation), raw !== null);
    },
    prepareNativeImport: (bytes: Uint8Array, checkpoints?: WorkbookOpenCheckpoints) => prepareImport("msheet", bytes, checkpoints),
    prepareXlsxImport: (bytes: Uint8Array, importOptions?: Pick<RuntimeXlsxImportOptions, "importSettings">, checkpoints?: WorkbookOpenCheckpoints) => prepareImport("xlsx", bytes, checkpoints, importOptions),
  });

  async function prepareImport(format: "msheet" | "xlsx", bytes: Uint8Array, checkpoints?: WorkbookOpenCheckpoints, importOptions?: Pick<RuntimeXlsxImportOptions, "importSettings">) {
    // XLSX preparation must use this persistence owner's captured environment,
    // never a file-format factory captured independently by the app.
    const importer = format === "msheet" ? adapter
      : new (await import("@msheet/workbook-xlsx/runtime")).RuntimeWorkbookXlsxAdapter({...runtime, importSettings: importOptions?.importSettings});
    const load = await importer.prepareImport(bytes, checkpoints);
    const canonical = await adapter.exportPrepared(load.prepared, checkpoints);
    let consumed = false;
    return Object.freeze({bytes: canonical.bytes, name: load.settings.workbookName ?? null, diagnostics: load.diagnostics,
      open(backend: BrowserPersistenceBackend, onState: WorkbookPersistenceOptions["onState"], navigation?: unknown) {
        if (consumed) throw new TypeError(`Prepared ${format === "msheet" ? "native" : "XLSX"} import has already been opened.`);
        consumed = true;
        return connect(backend, onState, openSession({prepared: load.prepared}, navigation), true);
      },
    });
  }

  function connect(backend: BrowserPersistenceBackend, onState: WorkbookPersistenceOptions["onState"], initial: ReturnType<typeof openSession>, hasStored: boolean) {
    let owned = initial;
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
            await backend.save(bytes, snapshot.settings.workbookName ?? undefined);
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
    reportState(hasStored ? "saved" : "idle");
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
        return replaceOwned(openSession({document}));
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
}
