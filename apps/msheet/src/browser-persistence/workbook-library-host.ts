import type {WorkbookRegionalSettings} from "./default-workbook-settings";
import {createWorkbookPreparationScheduler} from "./preparation-scheduler";
import {createWorkbookSession, loadPreparedWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {createWorkbookSessionPersistence, type openPersistedWorkbookSession, type WorkbookPersistenceState} from "./workbook-session-persistence";
import {createLibraryPersistenceBackend, WorkbookLibraryConflict, type StoredWorkbook, type WorkbookLibraryEntry, type WorkbookLibraryRepository} from "./workbook-library";
import {readWorkbookFileBytes, WorkbookFileOpenError, WorkbookOpenCancelledError} from "../workbook-file-open";
import {workbookFileFormat} from "../workbook-file-formats";
import {createWorkbookPosition, readWorkbookPosition, removeWorkbookPosition, type WorkbookPositionBinding, type WorkbookPositionStorage} from "./workbook-position";

export class WorkbookLibrarySaveError extends Error {
  constructor() {super("Save failed. Retry saving or download a copy before switching workbooks.");}
}
type Persistence = Awaited<ReturnType<typeof openPersistedWorkbookSession>>;
type Options = Omit<Parameters<typeof openPersistedWorkbookSession>[0], "backend" | "onState"> & {positionStorage?: WorkbookPositionStorage; yieldControl?: () => Promise<void>; newWorkbookSettings?: () => WorkbookRegionalSettings};
export type WorkbookOpenStage = "reading" | "preparing" | "calculating" | "saving";
export interface WorkbookOpenProgress {readonly fileName: string; readonly phase: string; readonly stage: WorkbookOpenStage}
/**
 * The coarse stage of every phase the import emits; React only renders it. A phase missing here keeps the previous
 * stage (progress never jumps backwards), and a test pins that every emitted phase is listed.
 */
export const WORKBOOK_OPEN_PHASE_STAGES: Readonly<Record<string, WorkbookOpenStage>> = Object.freeze({
  reading: "reading",
  xlsxUnzip: "preparing", xlsxParse: "preparing", mapDecodedXlsxWorkbook: "preparing", formulaMapping: "preparing",
  mapAuthoredCells: "preparing", attributeFilterVisibility: "preparing", decodeNative: "preparing", decodeAuthored: "preparing",
  formulaCalculation: "calculating", exportDocument: "calculating", reconstructResults: "calculating",
  encodeNative: "saving", serializeNative: "saving", gzipNative: "saving", saving: "saving",
});
/** A cancelled open could not remove its staged library record; the entry is still identifiable for removal. */
export class WorkbookOpenCleanupError extends Error {
  constructor(readonly entryId: string, readonly cause: unknown) {super("Opening was cancelled, but its partly saved copy could not be removed. Remove the new entry from the workbook list.");}
}
interface OpenWorkbook {entry: WorkbookLibraryEntry; persistence: Persistence; state: WorkbookPersistenceState; position: WorkbookPositionBinding}

/** App-owned library lifecycle. Spreadsheet renames go through session commands. */
export async function openWorkbookLibraryHost(repository: WorkbookLibraryRepository, options: Options) {
  const persistence = createWorkbookSessionPersistence(options);
  options = {...options, runtime: persistence.runtime};
  const adapter = new RuntimeMsheetFormatAdapter({...options.runtime, resultAgreement: "recompute"});
  const listeners = new Set<() => void>();
  let current: OpenWorkbook, busy = false, disposed = false;
  let pristineBlankId: string | null = null;
  let importRequest = 0;
  let progress: WorkbookOpenProgress | null = null;
  let opening: {cancel(): void; readonly cancellable: boolean; result: Promise<unknown>} | undefined;
  const cancelOpening = async () => {const active = opening; if (active) {active.cancel(); await active.result;}};

  const publish = () => {if (!disposed) listeners.forEach(listener => listener());};
  const serialize = async (document: RuntimeWorkbookDocument) => (await adapter.export(document)).bytes;
  const blank = async () => {
    let session;
    try {session = createWorkbookSession({...options.runtime, settings: options.newWorkbookSettings?.()}, options.onError);}
    catch (error) {
      try {options.onError(error);} catch { /* Reporting must not prevent startup recovery. */ }
      session = createWorkbookSession(options.runtime, options.onError);
    }
    try {return repository.create(await serialize(session.snapshot().workbook.document()));} finally {session.dispose();}
  };
  const prepare = async (record: StoredWorkbook, open: typeof persistence.open = persistence.open): Promise<OpenWorkbook> => {
    const opened = {entry: record.entry, state: "saved" as WorkbookPersistenceState} as OpenWorkbook;
    const saved = readWorkbookPosition(record.entry.id, options.positionStorage);
    opened.persistence = await open(
      createLibraryPersistenceBackend(repository, record, entry => {opened.entry = entry; if (current === opened) publish();}),
      state => {opened.state = state; if (current === opened) publish();}, saved?.navigation);
    opened.position = createWorkbookPosition(record.entry.id, opened.persistence.session, saved, options.positionStorage);
    return opened;
  };
  const entries = await repository.list(), activeId = await repository.active();
  const initial = entries.find(entry => entry.id === activeId) ?? entries[0];
  let storedInitial: StoredWorkbook | undefined;
  // An unopenable stored copy stays untouched as its own library entry: the
  // new workbook has a different ID, so autosave can never overwrite it.
  let unopenable: {entry: WorkbookLibraryEntry; document?: Uint8Array; error: unknown} | null = null;
  try {
    storedInitial = initial ? await repository.get(initial.id) : undefined;
    current = await prepare(storedInitial ?? await blank());
  }
  catch (error) {
    if (!initial) throw error;
    options.onError(error); unopenable = {...(storedInitial ?? {entry: initial}), error};
    current = await prepare(await blank());
  }
  try {if (activeId !== current.entry.id) await repository.setActive(current.entry.id);} catch (error) {current.persistence.dispose(); throw error;}
  current.position.activate();
  if (!initial) pristineBlankId = current.entry.id;
  const ensureSaved = async () => {
    if (current.persistence.session.snapshot().editing || current.persistence.session.snapshot().pendingCommandCount)
      throw new Error("Finish the current edit before managing workbooks.");
    await current.persistence.flush();
    if (current.persistence.state === "error") throw new WorkbookLibrarySaveError();
  };
  const operate = async <T>(handler: () => Promise<T>, discard = false): Promise<T> => {
    if (disposed || busy) throw new Error("The workbook library is busy.");
    busy = true; publish();
    try {
      current.position.flush();
      if (discard) await current.persistence.flush(); else await ensureSaved();
      if (disposed) throw new Error("The workbook library is closed.");
      return await handler();
    }
    finally {busy = false; publish();}
  };
  const adoptPrepared = async (next: OpenWorkbook, validate = () => {}) => {
    let activeChanged = false;
    try {
      if (disposed) throw new Error("The workbook library is closed.");
      validate();
      await repository.setActive(next.entry.id);
      activeChanged = true;
      if (disposed) throw new Error("The workbook library is closed.");
      validate();
    } catch (error) {
      next.position.dispose(); next.persistence.dispose();
      if (activeChanged) {
        try {await repository.setActive(current.entry.id);}
        catch (restoreError) {options.onError(restoreError);}
      }
      throw error;
    }
    const previous = current; previous.position.dispose(); current = next; pristineBlankId = null; importRequest++; previous.persistence.dispose(); next.position.activate(); publish();
  };
  const adopt = async (record: StoredWorkbook) => adoptPrepared(await prepare(record));
  const renameSession = async (opened: OpenWorkbook, name: string) => {
    const result = await opened.persistence.session.execute({kind: "workbook.setSettings", settings: {workbookName: name}});
    if (result.status === "rejected") throw new Error(result.message);
    if (result.status !== "committed" && result.status !== "unchanged") throw new Error("Rename was cancelled.");
    await opened.persistence.flush();
    if (opened.persistence.state === "error") throw new WorkbookLibrarySaveError();
  };
  const removeEntry = async (entry: Pick<WorkbookLibraryEntry, "id" | "version">) => {
    await repository.remove(entry.id, entry.version);
    removeWorkbookPosition(entry.id, options.positionStorage);
    try {localStorage.removeItem(`msheet-split-pane-preferences:${entry.id}`);} catch { /* Preferences are best effort. */ }
  };
  const importFile = async (file: File, old?: Pick<WorkbookLibraryEntry, "id" | "version">) => {
    while (opening) await cancelOpening();
    const request = ++importRequest, session = current.persistence.session, before = session.snapshot();
    let staged: StoredWorkbook | undefined, abortRead: (() => void) | undefined;
    let cancelled = false;
    const validate = () => {
      if (disposed || cancelled || request !== importRequest) throw new WorkbookOpenCancelledError();
      const now = current.persistence.session.snapshot();
      if (current.persistence.session !== session || now.workbook !== before.workbook || now.editing !== before.editing
        || now.pendingCommandCount > 0)
        throw new WorkbookFileOpenError("workbook-changed", "The workbook changed while the file was opening. Please open the file again.");
    };
    const reportProgress = (phase: string) => {
      validate();
      progress = Object.freeze({fileName: file.name, phase, stage: WORKBOOK_OPEN_PHASE_STAGES[phase] ?? progress?.stage ?? "reading"}); publish();
    };
    // The workspace is locked behind a progress notice while a file opens, so
    // longer slices only need to keep Cancel and repaint responsive. 8 ms
    // slices spent ~15% of a large open in clamped timer waits.
    const schedule = createWorkbookPreparationScheduler(50);
    const checkpoints = {
      onProgress: reportProgress,
      async yieldControl() {validate(); await (options.yieldControl ? options.yieldControl() : schedule()); validate();},
    };
    // Lock before any I/O, and retain it through rollback of a staged record.
    const result = operate(async () => {
      try {
        reportProgress("reading");
        await checkpoints.yieldControl();
        const bytes = await Promise.race([readWorkbookFileBytes(file, options.runtime),
          new Promise<never>((_resolve, reject) => {abortRead = () => reject(new WorkbookOpenCancelledError());})]);
        abortRead = undefined;
        validate();
        const imported = workbookFileFormat(file) === "msheet"
          ? await persistence.prepareNativeImport(bytes, checkpoints) : await persistence.prepareXlsxImport(bytes, {importSettings: options.newWorkbookSettings?.()}, checkpoints);
        reportProgress("saving");
        await checkpoints.yieldControl();
        const record = staged = await repository.create(imported.bytes, imported.name, file.name, file);
        validate();
        const next = await prepare(record, async (backend, onState, navigation) => imported.open(backend, onState, navigation));
        await adoptPrepared(next, validate);
        let removalError: unknown = null;
        if (old) {
          try {await removeEntry(old);}
          catch (error) {
            removalError = error;
            try {options.onError(error);} catch { /* Reporting must not turn a successful open into a failure. */ }
          }
        }
        return {diagnostics: imported.diagnostics, removalError};
      } catch (error) {
        if (staged && current.entry.id !== staged.entry.id) {
          // Retry once: a cancelled open must not finish clean while its staged record remains.
          let cleanupError: unknown;
          for (let attempt = 0; attempt < 2; attempt++) {
            try {await repository.remove(staged.entry.id, staged.entry.version); cleanupError = undefined; break;}
            catch (failure) {cleanupError = failure; options.onError(failure);}
          }
          if (cleanupError !== undefined) throw new WorkbookOpenCleanupError(staged.entry.id, cleanupError);
        }
        if (cancelled || disposed || error instanceof WorkbookOpenCancelledError) return null;
        throw error;
      } finally {progress = null;}
    });
    // Adoption switches sessions atomically before publication. Cancellation ends
    // at that same boundary, while the operation lock still covers old-copy removal.
    const active = {result, get cancellable() {return current.persistence.session === session;},
      cancel() {if (this.cancellable) {cancelled = true; abortRead?.();}}};
    opening = active;
    try {return await result;}
    finally {if (opening === active) {opening = undefined; progress = null; publish();}}
  };
  return {
    get session() {return current.persistence.session;},
    get position() {return current.position;},
    get entry() {return current.entry;},
    get state() {return current.state;},
    get busy() {return busy;},
    get progress() {return progress;},
    /** True from the moment a file open starts until it ends, including the lock acquisition before the first progress. */
    get opening() {return opening !== undefined;},
    get canCancelOpen() {return opening?.cancellable ?? false;},
    cancelOpen() {opening?.cancel();},
    subscribe(listener: () => void) {listeners.add(listener); return () => {listeners.delete(listener);};},
    list: () => repository.list(),
    async create() {if (opening) await cancelOpening(); return operate(async () => {
      if (current.entry.id === pristineBlankId && current.entry.version === 1) return;
      await adopt(await blank()); pristineBlankId = current.entry.id;
    });},
    async open(id: string) {if (opening) await cancelOpening(); return operate(async () => {if (id !== current.entry.id) await adopt(await repository.get(id));});},
    async import(file: File) {return (await importFile(file))?.diagnostics ?? null;},
    importReplacing: (file: File, oldId: string, expectedVersion: number) => importFile(file, {id: oldId, version: expectedVersion}),
    async rename(id: string, name: string) {
      name = name.trim(); if (!name) throw new Error("A workbook name is required.");
      return operate(async () => {
        if (id === current.entry.id) {await renameSession(current, name); return;}
        const opened = await prepare(await repository.get(id));
        try {await renameSession(opened, name);} finally {opened.position.dispose(); opened.persistence.dispose();}
      });
    },
    async duplicate(id: string, name: string) {
      name = name.trim(); if (!name) throw new Error("A workbook name is required.");
      return operate(async () => {
        // Stage the renamed document before adding the new library entry.
        const source = await repository.get(id);
        // Another tab saved the current workbook since this tab opened it: copying the stored version would silently
        // copy that tab's edits instead of what this tab shows.
        if (id === current.entry.id && source.entry.version !== current.entry.version) throw new WorkbookLibraryConflict();
        const load = await adapter.prepareImport(source.document);
        const loaded = loadPreparedWorkbookSession(load.prepared, options.runtime ?? {}, options.onError);
        if (loaded.status !== "loaded") throw Object.assign(new Error(loaded.message), {code: loaded.code});
        let clone: StoredWorkbook;
        try {
          const result = await loaded.session.execute({kind: "workbook.setSettings", settings: {workbookName: name}});
          if (result.status === "rejected") throw new Error(result.message);
          if (result.status !== "committed" && result.status !== "unchanged") throw new Error("Duplication was cancelled.");
          clone = await repository.create(await serialize(loaded.session.snapshot().workbook.document()), name);
        } finally {loaded.session.dispose();}
        try {await adopt(clone);}
        catch (error) {
          // A failed copy must not leave its entry behind. Retry the removal once; report each failure, never swallow.
          for (let attempt = 0; attempt < 2; attempt++) {
            try {await repository.remove(clone.entry.id, clone.entry.version); break;}
            catch (failure) {options.onError(failure);}
          }
          throw error;
        }
      });
    },
    async remove(id: string) {
      return operate(async () => {
        const entries = await repository.list(), entry = entries.find(entry => entry.id === id);
        if (!entry) throw new WorkbookLibraryConflict();
        if (id === current.entry.id) {
          const candidate = entries.find(entry => entry.id !== id);
          let next: OpenWorkbook;
          if (candidate) {
            try {next = await prepare(await repository.get(candidate.id));}
            catch (error) {options.onError(error); next = await prepare(await blank());}
          } else next = await prepare(await blank());
          await adoptPrepared(next);
        }
        await removeEntry(entry);
      });
    },
    async document(id: string) {
      if (id === current.entry.id) return current.persistence.session.snapshot().workbook.document();
      return (await adapter.import((await repository.get(id)).document)).document;
    },
    async bytes(id: string) {
      if (id === current.entry.id) {
        await current.persistence.flush();
        // Save a Copy still rescues committed edits when autosave failed, and downloads what this tab shows when
        // another tab saved a different version of the workbook since.
        const local = () => serialize(current.persistence.session.snapshot().workbook.document());
        if (current.persistence.state === "error") return local();
        const stored = await repository.get(id);
        return stored.entry.version === current.entry.version ? stored.document : local();
      }
      return (await repository.get(id)).document;
    },
    /** Set when startup could not open the stored workbook; its copy is still in the library. */
    get unopenable() {return unopenable ? {entry: unopenable.entry, error: unopenable.error} : null;},
    /** The stored bytes, when storage could read them, even if the format cannot open them. */
    unopenableBytes() {return unopenable?.document ?? null;},
    dismissUnopenable() {if (unopenable) {unopenable = null; publish();}},
    retry() {current.persistence.retry();},
    async saveAsNew() {
      return operate(async () => {
        const document = current.persistence.session.snapshot().workbook.document();
        await adopt(await repository.create(await serialize(document), document.settings.workbookName ?? null, current.entry.fileName));
      }, true);
    },
    /** The UI must explicitly confirm discarding the current unsaved version. */
    async reloadSaved() {return operate(async () => {await adopt(await repository.get(current.entry.id));}, true);},
    async flush() {await current.persistence.flush();},
    flushPosition() {current.position.flush();},
    dispose() {if (disposed) return; current.position.dispose(); disposed = true; opening?.cancel(); importRequest++; listeners.clear(); current.persistence.dispose();},
  };
}
export type WorkbookLibraryHost = Awaited<ReturnType<typeof openWorkbookLibraryHost>>;
