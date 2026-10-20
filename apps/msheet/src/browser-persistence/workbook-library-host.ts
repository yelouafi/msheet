import {createWorkbookSession, loadPreparedWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {createWorkbookSessionPersistence, type openPersistedWorkbookSession, type WorkbookPersistenceState} from "./workbook-session-persistence";
import {createLibraryPersistenceBackend, WorkbookLibraryConflict, type StoredWorkbook, type WorkbookLibraryEntry, type WorkbookLibraryRepository} from "./workbook-library";
import {readWorkbookFile, readWorkbookFileBytes, WorkbookFileOpenError} from "../workbook-file-open";
import {workbookFileFormat} from "../workbook-file-formats";
import {createWorkbookPosition, readWorkbookPosition, removeWorkbookPosition, type WorkbookPositionBinding, type WorkbookPositionStorage} from "./workbook-position";

export class WorkbookLibrarySaveError extends Error {
  constructor() {super("Save failed. Retry saving or download a copy before switching workbooks.");}
}
type Persistence = Awaited<ReturnType<typeof openPersistedWorkbookSession>>;
type Options = Omit<Parameters<typeof openPersistedWorkbookSession>[0], "backend" | "onState"> & {positionStorage?: WorkbookPositionStorage};
interface OpenWorkbook {entry: WorkbookLibraryEntry; persistence: Persistence; state: WorkbookPersistenceState; position: WorkbookPositionBinding}

/** App-owned library lifecycle. Spreadsheet renames go through session commands. */
export async function openWorkbookLibraryHost(repository: WorkbookLibraryRepository, options: Options) {
  const persistence = createWorkbookSessionPersistence(options);
  options = {...options, runtime: persistence.runtime};
  const adapter = new RuntimeMsheetFormatAdapter({...options.runtime, resultAgreement: "recompute"});
  const listeners = new Set<() => void>();
  let current: OpenWorkbook, busy = false, disposed = false;
  let importRequest = 0;
  const publish = () => {if (!disposed) listeners.forEach(listener => listener());};
  const serialize = async (document: RuntimeWorkbookDocument) => (await adapter.export(document)).bytes;
  const blank = async () => {
    const session = createWorkbookSession(options.runtime, options.onError);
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
    const previous = current; previous.position.dispose(); current = next; importRequest++; previous.persistence.dispose(); next.position.activate(); publish();
  };
  const adopt = async (record: StoredWorkbook) => adoptPrepared(await prepare(record));
  const renameSession = async (opened: OpenWorkbook, name: string) => {
    const result = await opened.persistence.session.execute({kind: "workbook.setSettings", settings: {workbookName: name}});
    if (result.status === "rejected") throw new Error(result.message);
    if (result.status !== "committed" && result.status !== "unchanged") throw new Error("Rename was cancelled.");
    await opened.persistence.flush();
    if (opened.persistence.state === "error") throw new WorkbookLibrarySaveError();
  };
  return {
    get session() {return current.persistence.session;},
    get position() {return current.position;},
    get entry() {return current.entry;},
    get state() {return current.state;},
    get busy() {return busy;},
    subscribe(listener: () => void) {listeners.add(listener); return () => {listeners.delete(listener);};},
    list: () => repository.list(),
    async create() {return operate(async () => {await adopt(await blank());});},
    async open(id: string) {return operate(async () => {if (id !== current.entry.id) await adopt(await repository.get(id));});},
    async import(file: File) {
      const request = ++importRequest, session = current.persistence.session, before = session.snapshot();
      let staged: StoredWorkbook | undefined;
      const validate = () => {
        if (disposed || request !== importRequest) throw new Error("Workbook opening was cancelled.");
        const now = current.persistence.session.snapshot();
        if (current.persistence.session !== session || now.workbook !== before.workbook || now.editing !== before.editing
          || now.pendingCommandCount > 0)
          throw new WorkbookFileOpenError("workbook-changed", "The workbook changed while the file was opening. Please open the file again.");
      };
      try {
        // File reads do not lock the workspace; New/Open can cancel a slow read.
        const native = workbookFileFormat(file) === "msheet"
          ? await persistence.prepareNativeImport(await readWorkbookFileBytes(file, options.runtime)) : undefined;
        const imported = native ? undefined : await readWorkbookFile(file, options.runtime);
        if (disposed || request !== importRequest) return null;
        return await operate(async () => {
          if (request !== importRequest) return null;
          validate();
          const bytes = native?.bytes ?? await serialize(imported!.document);
          validate();
          const record = staged = await repository.create(bytes, native ? native.name : imported!.document.settings.workbookName ?? null, file.name);
          validate();
          const next = await prepare(record, native ? async (backend, onState, navigation) => native.open(backend, onState, navigation) : persistence.open);
          await adoptPrepared(next, validate);
          return native?.diagnostics ?? imported!.diagnostics;
        });
      } catch (error) {
        if (staged && current.entry.id !== staged.entry.id) {
          try {await repository.remove(staged.entry.id, staged.entry.version);}
          catch (cleanupError) {options.onError(cleanupError);}
        }
        if (disposed || request !== importRequest) return null;
        throw error;
      }
    },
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
        await adopt(clone);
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
        await repository.remove(id, entry.version);
        removeWorkbookPosition(id, options.positionStorage);
        try {localStorage.removeItem(`msheet-split-pane-preferences:${id}`);} catch { /* Preferences are best effort. */ }
      });
    },
    async document(id: string) {
      if (id === current.entry.id) return current.persistence.session.snapshot().workbook.document();
      return (await adapter.import((await repository.get(id)).document)).document;
    },
    async bytes(id: string) {
      if (id === current.entry.id) {
        await current.persistence.flush();
        // Save a Copy still rescues committed edits when autosave failed.
        if (current.persistence.state === "error") return serialize(current.persistence.session.snapshot().workbook.document());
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
    dispose() {if (disposed) return; current.position.dispose(); disposed = true; importRequest++; listeners.clear(); current.persistence.dispose();},
  };
}
export type WorkbookLibraryHost = Awaited<ReturnType<typeof openWorkbookLibraryHost>>;
