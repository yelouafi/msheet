import type {WorkbookRegionalSettings} from "./default-workbook-settings";
import {createWorkbookPreparationScheduler} from "./preparation-scheduler";
import {createWorkbookSession, loadPreparedWorkbookSession} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {createWorkbookSessionPersistence, type openPersistedWorkbookSession, type WorkbookPersistenceState} from "./workbook-session-persistence";
import {createLibraryPersistenceBackend, newFileLinkId, WorkbookLibraryConflict, type StoredWorkbook, type WorkbookFileLink, type WorkbookLibraryEntry, type WorkbookLibraryRepository, type WorkbookVersionKey, type WorkbookVersionRecord} from "./workbook-library";
import {fileFingerprint, isLinkableWorkbookFile, type WorkbookFileAccess, type WorkbookFileHandle} from "./workbook-file-access";
import {readWorkbookFileBytes, WorkbookFileOpenError, WorkbookOpenCancelledError} from "../workbook-file-open";
import {workbookFileFormat} from "../workbook-file-formats";
import {createWorkbookPosition, readWorkbookPosition, removeWorkbookPosition, type WorkbookPositionBinding, type WorkbookPositionStorage} from "./workbook-position";

export class WorkbookLibrarySaveError extends Error {
  constructor() {super("Save failed. Retry saving or download a copy before switching workbooks.");}
}
/**
 * A restore that stopped before changing anything: the version does not open, it has a sheet named `sheetName` like the
 * current workbook name, or the current content could not be kept as a version (nothing is then stored).
 */
export class WorkbookRestoreError extends Error {
  constructor(readonly reason: "unopenable" | "nameConflict" | "keep", readonly cause: unknown, readonly sheetName?: string) {super(`Restore failed (${reason}).`);}
}
type Persistence = Awaited<ReturnType<typeof openPersistedWorkbookSession>>;
type Options = Omit<Parameters<typeof openPersistedWorkbookSession>[0], "backend" | "onState"> & {positionStorage?: WorkbookPositionStorage; yieldControl?: () => Promise<void>; newWorkbookSettings?: () => WorkbookRegionalSettings;
  /** File System Access where the browser has it: Save then also writes a workbook's linked .msheet file. */
  fileAccess?: WorkbookFileAccess;
  /** The clock version-history snapshots are timed by (default `Date.now`). */
  now?: () => number};
/** Autosave adds a version-history snapshot only when the newest one is at least this old. */
export const AUTO_VERSION_INTERVAL_MS = 10 * 60 * 1000;
/**
 * Why Save could not write the linked file. "browserSave": the browser copy is not saved; "conflict": another tab saved
 * a newer version; "relinked": another tab linked the workbook to another file (`linkedTo`), which Save then targets.
 */
export type WorkbookFileSaveFailure = "permission" | "notFound" | "browserSave" | "conflict" | "unlinked" | "relinked" | "other";
export type WorkbookFileSaveResult = {status: "saved" | "upToDate" | "cancelled" | "saveAs"}
  | {status: "failed"; reason: WorkbookFileSaveFailure; linkedTo?: string};
/** Whether a file read back holds exactly `bytes`. */
const holds = async (file: File, bytes: Uint8Array) => {
  if (file.size !== bytes.byteLength) return false;
  const read = new Uint8Array(await file.arrayBuffer());
  return read.every((byte, index) => byte === bytes[index]);
};
/** The answer to "the file changed on disk since msheet last read or wrote it". */
export type WorkbookFileChangedChoice = "overwrite" | "saveAs" | "cancel";
const fileErrorReason = (error: unknown): WorkbookFileSaveFailure => {
  const name = (error as {name?: unknown} | null)?.name;
  return name === "NotFoundError" ? "notFound" : name === "NotAllowedError" || name === "SecurityError" ? "permission" : "other";
};
/** A workbook and one of its stored versions. */
export interface WorkbookVersionTarget {readonly id: string; readonly version: number}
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
interface OpenWorkbook {entry: WorkbookLibraryEntry; persistence: Persistence; state: WorkbookPersistenceState; position: WorkbookPositionBinding; link: WorkbookFileLink | null}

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
  const fileAccess = options.fileAccess;
  // A permission request started in the user's Save gesture, for the workbook that was current then.
  let permissionRequest: {opened: OpenWorkbook; granted: Promise<boolean>} | undefined;
  // Saves to the file run one after another: each waits for the previous one, then makes its own full pass.
  let fileSaves: Promise<unknown> = Promise.resolve();
  const now = options.now ?? Date.now;
  // Snapshot writes run one after another; a failure only posts `historyWarning` (until dismissed).
  let versionWrites: Promise<unknown> = Promise.resolve(), historyWarning: {id: number} | null = null, historyWarnings = 0;

  const publish = () => {if (!disposed) listeners.forEach(listener => listener());};
  const serialize = async (document: RuntimeWorkbookDocument) => (await adapter.export(document)).bytes;
  /**
   * Snapshots a workbook's stored version after the save that wrote it, never delaying or failing that save. A full
   * quota retries once, dropping the oldest snapshot in the same transaction; any other failure, or a second one, posts
   * `historyWarning`.
   */
  const recordVersion = ({id, version}: WorkbookVersionTarget, kind: "auto" | "manual") => {
    const write = (evictOldest = false) => repository.snapshot(id, version, kind,
      {now: now(), minAgeMs: kind === "auto" ? AUTO_VERSION_INTERVAL_MS : undefined, evictOldest});
    const running = versionWrites.then(async () => {
      if (disposed) return;
      try {
        try {await write();}
        catch (error) {
          if ((error as {name?: unknown} | null)?.name !== "QuotaExceededError") throw error;
          await write(true);
        }
      } catch {historyWarning ??= {id: ++historyWarnings}; publish();}
    });
    versionWrites = running;
    return running;
  };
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
    const opened = {entry: record.entry, state: "saved" as WorkbookPersistenceState, link: null} as OpenWorkbook;
    // Loaded with the record, so Save's permission request can start synchronously in the user's gesture. A link that
    // cannot be read leaves the workbook unlinked (the header then says it is saved only in this browser).
    if (fileAccess) {
      try {opened.link = await repository.link(record.entry.id);}
      catch (error) {options.onError(error);}
    }
    const saved = readWorkbookPosition(record.entry.id, options.positionStorage);
    opened.persistence = await open(
      createLibraryPersistenceBackend(repository, record, entry => {opened.entry = entry; if (current === opened) publish(); void recordVersion(entry, "auto");}),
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
  /** `activate: false` keeps the active-workbook preference as it is (the same workbook reopened). */
  const adoptPrepared = async (next: OpenWorkbook, validate = () => {}, activate = true) => {
    let activeChanged = false;
    try {
      if (disposed) throw new Error("The workbook library is closed.");
      validate();
      if (activate) await repository.setActive(next.entry.id);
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
  /**
   * Native bytes with the workbook name set (null: no name) by load, rename, serialize; the bytes unchanged when they have
   * that name. Rejects when they do not open, or with a "nameConflict" restore error when a sheet has that name.
   */
  const withWorkbookName = async (bytes: Uint8Array, name: string | null) => {
    const loaded = loadPreparedWorkbookSession((await adapter.prepareImport(bytes)).prepared, options.runtime ?? {}, options.onError);
    if (loaded.status !== "loaded") throw Object.assign(new Error(loaded.message), {code: loaded.code});
    try {
      if ((loaded.session.snapshot().workbook.settings.workbookName ?? null) === name) return bytes;
      const result = await loaded.session.execute({kind: "workbook.setSettings", settings: {workbookName: name}});
      const sheet = loaded.session.snapshot().workbook.sheets.find(sheet => sheet.name.trim().toUpperCase() === name?.toUpperCase());
      if (result.status === "rejected" && sheet) throw new WorkbookRestoreError("nameConflict", new Error(result.message), sheet.name);
      if (result.status === "rejected") throw new Error(result.message);
      if (result.status !== "committed" && result.status !== "unchanged") throw new Error("Renaming the workbook was cancelled.");
      return await serialize(loaded.session.snapshot().workbook.document());
    } finally {loaded.session.dispose();}
  };
  /** Adds `bytes` under `name` as a new entry (no link, no history) and switches to it; a failed switch removes it. */
  const adoptCopy = async (bytes: Uint8Array, name: string) => {
    const clone = await repository.create(await withWorkbookName(bytes, name), name);
    try {await adopt(clone);}
    catch (error) {
      // A failed copy must not leave its entry behind. Retry the removal once; report each failure, never swallow.
      for (let attempt = 0; attempt < 2; attempt++) {
        try {await repository.remove(clone.entry.id, clone.entry.version); break;}
        catch (failure) {options.onError(failure);}
      }
      throw error;
    }
  };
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
  const fileUpToDate = (opened: OpenWorkbook) => !!opened.link && opened.link.version === opened.entry.version && opened.state === "saved";
  const failed = (reason: WorkbookFileSaveFailure): WorkbookFileSaveResult => ({status: "failed", reason});
  /**
   * Writes the stored current version to the linked file: permission, browser save, version check, then the file.
   * The bytes always come from storage, never from this tab's session: a stale tab (another tab saved since) or an
   * unsaved browser copy refuses, so the file can only ever hold a version the library holds too.
   */
  const writeLinkedFile = async (opened: OpenWorkbook, link: WorkbookFileLink, access: WorkbookFileAccess,
    confirmChanged: () => Promise<WorkbookFileChangedChoice>, requested: Promise<boolean> | undefined,
    onStored: (target: WorkbookVersionTarget) => void): Promise<WorkbookFileSaveResult> => {
    const snapshot = opened.persistence.session.snapshot();
    // Nothing to write: no permission needed. The stored link confirms it (another tab may have written the file since).
    if (!requested && fileUpToDate(opened) && !snapshot.editing && !snapshot.pendingCommandCount) {
      try {
        const stored = await repository.link(opened.entry.id);
        if (stored?.linkId === link.linkId && stored.version === opened.entry.version) {onStored(opened.entry); return {status: "upToDate"};}
        // Another tab linked another file: adopt it rather than confirm (or write) this tab's file.
        if (stored && stored.linkId !== link.linkId) {
          opened.link = stored; if (current === opened) publish();
          return {status: "failed", reason: "relinked", linkedTo: stored.name};
        }
      }
      catch (error) {options.onError(error);}
    }
    // A stale tab (another tab saved or deleted the workbook since) conflicts whatever the permission answer; the
    // request itself started in the gesture. Other read failures are left to the checks below.
    try {if ((await repository.get(opened.entry.id)).entry.version > opened.entry.version) return failed("conflict");}
    catch (error) {if (error instanceof WorkbookLibraryConflict) return failed("conflict");}
    try {if (!await (requested ?? access.permission(link.handle, false))) return failed("permission");}
    catch (error) {return failed(fileErrorReason(error) === "notFound" ? "notFound" : "permission");}
    if (disposed || current !== opened) return failed("other");
    try {await ensureSaved();} catch {return failed("browserSave");}
    if (disposed || current !== opened) return failed("other");
    let stored: StoredWorkbook;
    try {stored = await repository.get(opened.entry.id);}
    catch (error) {return failed(error instanceof WorkbookLibraryConflict ? "conflict" : "other");}
    if (opened.state !== "saved") return failed("browserSave");
    if (stored.entry.version !== opened.entry.version) return failed("conflict");
    onStored(stored.entry);
    // Another tab may have written the file (or unlinked it) since this tab loaded the link.
    let fresh: WorkbookFileLink | null;
    try {fresh = await repository.link(opened.entry.id);} catch (error) {options.onError(error); return failed("other");}
    opened.link = fresh; if (current === opened) publish();
    if (!fresh) return failed("unlinked");
    // Another tab linked the workbook to another file: never write a file the user did not ask for. The header now
    // names the new file; Save again writes it.
    if (fresh.linkId !== link.linkId) return {status: "failed", reason: "relinked", linkedTo: fresh.name};
    if (fresh.version === stored.entry.version) return {status: "upToDate"};
    let onDisk: File;
    try {onDisk = await access.read(fresh.handle);} catch (error) {return failed(fileErrorReason(error));}
    const known = fresh.fingerprint;
    if (!known || known.size !== onDisk.size || known.lastModified !== onDisk.lastModified) {
      const choice = await confirmChanged();
      if (choice === "cancel") return {status: "cancelled"};
      if (choice === "saveAs") return {status: "saveAs"};
      // The question may have waited a long time: another tab may have saved a newer version (and written it to the
      // file) or unlinked the file meanwhile. Check again before overwriting anything.
      let latest: StoredWorkbook, relinked: WorkbookFileLink | null;
      try {latest = await repository.get(opened.entry.id); relinked = await repository.link(opened.entry.id);}
      catch (error) {return failed(error instanceof WorkbookLibraryConflict ? "conflict" : "other");}
      if (!relinked || relinked.linkId !== fresh.linkId) {
        opened.link = relinked; if (current === opened) publish();
        return relinked ? {status: "failed", reason: "relinked", linkedTo: relinked.name} : failed("unlinked");
      }
      if (latest.entry.version !== opened.entry.version || relinked.version !== fresh.version) return failed("conflict");
    }
    try {await access.write(fresh.handle, stored.document);} catch (error) {return failed(fileErrorReason(error));}
    // The fingerprint is recorded only when the file read back can be what was written: anything else may be another
    // application's replacement, which the next Save must then ask about (unknown fingerprint).
    let fingerprint = null;
    try {
      const readBack = await access.read(fresh.handle);
      if (await holds(readBack, stored.document)) fingerprint = fileFingerprint(readBack);
    } catch (error) {options.onError(error);}
    const written: WorkbookFileLink = {...fresh, version: stored.entry.version, fingerprint};
    // Only this link is updated: one removed or re-pointed meanwhile (in another tab) stays as it is, and this tab
    // adopts it. The file holds the new version even if recording that fails (the entry was deleted, say).
    let stillLinked = true;
    try {stillLinked = await repository.updateLink(opened.entry.id, written);} catch (error) {options.onError(error);}
    if (stillLinked) opened.link = written;
    else try {opened.link = await repository.link(opened.entry.id);} catch (error) {options.onError(error); opened.link = null;}
    if (current === opened) publish();
    return {status: "saved"};
  };
  const importFile = async (file: File, old?: Pick<WorkbookLibraryEntry, "id" | "version">, handle?: WorkbookFileHandle) => {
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
        // Only a native file opened with a handle is linked; its fingerprint is the file as read.
        const link = handle && fileAccess && isLinkableWorkbookFile(file.name) ? {handle, name: file.name, fingerprint: fileFingerprint(file)} : undefined;
        const record = staged = await repository.create(imported.bytes, imported.name, file.name, file, link);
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
    /** The current workbook's linked disk file; `upToDate` when the file holds the saved current version. */
    get fileLink(): {name: string; upToDate: boolean} | null {
      return fileAccess && current.link ? {name: current.link.name, upToDate: fileUpToDate(current)} : null;
    },
    /**
     * Starts the read-write permission request for the linked file. Call it synchronously in the user's Save gesture
     * (before anything waits): the next `saveToFile` uses its answer.
     */
    requestFilePermission(): Promise<boolean> {
      const opened = current, link = opened.link;
      if (!link || !fileAccess) return Promise.resolve(false);
      let granted: Promise<boolean>;
      try {granted = fileAccess.permission(link.handle, true).catch(() => false);} catch {granted = Promise.resolve(false);}
      permissionRequest = {opened, granted};
      return granted;
    },
    /**
     * Save to the linked file (autosave never writes it). `confirmChanged` asks what to do when the file changed on
     * disk since msheet last read or wrote it. A failure leaves the file intact and the browser copy as it is.
     * `onStored` gets the version the browser copy holds once Save verified it is saved and current.
     */
    saveToFile(confirmChanged: () => Promise<WorkbookFileChangedChoice>, onStored: (target: WorkbookVersionTarget) => void = () => {}): Promise<WorkbookFileSaveResult> {
      if (disposed || busy) return Promise.reject(new Error("The workbook library is busy."));
      const opened = current, link = opened.link, access = fileAccess;
      if (!link || !access) return Promise.resolve(failed("other"));
      // This Save's own permission request (from its gesture), taken now: a later Save's request is its own.
      const requested = permissionRequest?.opened === opened ? permissionRequest.granted : undefined;
      permissionRequest = undefined;
      // The link this Save asked permission for: an in-memory update of it (version, fingerprint) counts, another link
      // (adopted by an earlier Save) does not.
      const running = fileSaves.then(() => writeLinkedFile(opened, opened.link?.linkId === link.linkId ? opened.link : link, access, confirmChanged, requested, onStored));
      fileSaves = running.catch(() => {});
      return running;
    },
    /**
     * Save as… to a file from the save picker (which grants write permission). The file gets the stored current
     * version, and the workbook is linked to it, when the browser copy is saved and current; otherwise (a failed browser
     * save, another tab's newer version, a deleted entry) it gets this tab's content as a rescue copy and nothing is
     * linked. Resolves whether the workbook is now linked to the file; rejects when the file could not be written.
     */
    saveToNewFile(handle: WorkbookFileHandle): Promise<{linked: boolean}> {
      const opened = current, access = fileAccess;
      if (!access) return Promise.reject(new Error("Saving to a file is not available."));
      // Queued with Save's file writes: a Save in progress must not record its link over this one.
      const running = fileSaves.then(async () => {
        let stored: StoredWorkbook | undefined;
        try {
          await opened.persistence.flush();
          const candidate = await repository.get(opened.entry.id);
          if (opened.state === "saved" && candidate.entry.version === opened.entry.version) stored = candidate;
        } catch (error) {if (!(error instanceof WorkbookLibraryConflict)) options.onError(error);}
        const bytes = stored?.document ?? await serialize(opened.persistence.session.snapshot().workbook.document());
        await access.write(handle, bytes);
        if (!stored || !isLinkableWorkbookFile(handle.name)) return {linked: false};
        let fingerprint = null;
        try {
          const readBack = await access.read(handle);
          if (await holds(readBack, bytes)) fingerprint = fileFingerprint(readBack);
        } catch (error) {options.onError(error);}
        const link: WorkbookFileLink = {linkId: newFileLinkId(), handle, name: handle.name, version: stored.entry.version, fingerprint};
        // Linked only if the version written is still the stored one: otherwise the file is a copy of a superseded
        // version, and the previous link stays.
        let linked = false;
        try {linked = await repository.linkIfCurrent(opened.entry.id, link);} catch (error) {options.onError(error);}
        if (!linked) return {linked: false};
        opened.link = link; if (current === opened) publish();
        return {linked: true};
      });
      fileSaves = running.catch(() => {});
      return running;
    },
    /**
     * Links the current workbook to a file reopened through the picker or a drop when the user opened its saved copy
     * instead. The file counts as holding the saved version only if its bytes are the stored document; otherwise its
     * version and content are unknown, and the first Save asks before overwriting it. Only native files are linked.
     */
    async relinkFile(handle: WorkbookFileHandle) {
      if (!fileAccess || !isLinkableWorkbookFile(handle.name)) return;
      const opened = current, linkId = newFileLinkId();
      const [file, stored] = await Promise.all([fileAccess.read(handle), repository.get(opened.entry.id)]);
      let link: WorkbookFileLink = {linkId, handle, name: handle.name, version: stored.entry.version, fingerprint: fileFingerprint(file)};
      const same = stored.entry.version === opened.entry.version && await holds(file, stored.document);
      if (!same || !await repository.linkIfCurrent(opened.entry.id, link)) {
        link = {linkId, handle, name: handle.name, version: null, fingerprint: null};
        await repository.setLink(opened.entry.id, link);
      }
      opened.link = link; if (current === opened) publish();
    },
    /** IDs of the library workbooks linked to a disk file (none without File System Access). */
    linkedIds: async (): Promise<string[]> => fileAccess ? repository.linkedIds() : [],
    /**
     * Removes this tab's link. A link another tab made meanwhile is left in place and adopted instead; resolves whether
     * the link was removed.
     */
    async unlinkFile(): Promise<boolean> {
      const opened = current, link = opened.link;
      if (!link) return false;
      const removed = await repository.unlink(opened.entry.id, link.linkId);
      opened.link = removed ? null : await repository.link(opened.entry.id);
      if (current === opened) publish();
      return removed;
    },
    /**
     * Save's snapshot of the version Save stored (`target`, as `saveToFile` reports it or as Save read it right after
     * the browser save); skipped when that is no longer the stored version or the newest snapshot holds it already.
     */
    saveVersion(target: WorkbookVersionTarget): Promise<void> {return recordVersion(target, "manual");},
    /** The current workbook's version history, newest first, once the snapshots already started are written. */
    listVersions(): Promise<WorkbookVersionRecord[]> {const {id} = current.entry; return versionWrites.then(() => repository.listVersions(id));},
    /** Set when a version-history snapshot could not be written; the save itself succeeded. */
    get historyWarning() {return historyWarning;},
    dismissHistoryWarning() {if (historyWarning) {historyWarning = null; publish();}},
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
    /** With `handle` (Open… through the file picker), a native file stays linked to the new entry. */
    async import(file: File, {handle}: {handle?: WorkbookFileHandle} = {}) {return (await importFile(file, undefined, handle))?.diagnostics ?? null;},
    importReplacing: (file: File, oldId: string, expectedVersion: number, {handle}: {handle?: WorkbookFileHandle} = {}) =>
      importFile(file, {id: oldId, version: expectedVersion}, handle),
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
        const source = await repository.get(id);
        // Another tab saved the current workbook since this tab opened it: copying the stored version would silently
        // copy that tab's edits instead of what this tab shows.
        if (id === current.entry.id && source.entry.version !== current.entry.version) throw new WorkbookLibraryConflict();
        await adoptCopy(source.document, name);
      });
    },
    /**
     * Replaces the current workbook's content with a version-history snapshot, keeping its id, name, source and file
     * link. The snapshot must open under the current name first; then it is saved as the next version together with a
     * "before-restore" version of the current content (both or neither; a stale tab conflicts) and reopened as a fresh
     * session, so undo history starts empty.
     */
    async restoreVersion(key: WorkbookVersionKey) {
      return operate(async () => {
        const opened = current, {id, version} = opened.entry, name = opened.persistence.session.snapshot().workbook.settings.workbookName ?? null;
        if (key[0] !== id) throw new Error("This version belongs to another workbook.");
        let bytes: Uint8Array;
        try {bytes = await withWorkbookName(await repository.versionBytes(id, key), name);}
        catch (error) {throw error instanceof WorkbookRestoreError ? error : new WorkbookRestoreError("unopenable", error);}
        let entry: WorkbookLibraryEntry;
        try {entry = await repository.restore(id, version, bytes, name, now());}
        catch (error) {throw error instanceof WorkbookLibraryConflict ? error : new WorkbookRestoreError("keep", error);}
        // Stored: the same workbook reopens whatever happens to the active-workbook preference.
        await adoptPrepared(await prepare({entry, document: bytes}), undefined, false);
      });
    },
    /** Opens a version-history snapshot of the current workbook as a new workbook named `name`, and switches to it. */
    async openVersionAsCopy(key: WorkbookVersionKey, name: string) {
      return operate(async () => {
        if (key[0] !== current.entry.id) throw new Error("This version belongs to another workbook.");
        await adoptCopy(await repository.versionBytes(current.entry.id, key), name);
      });
    },
    /** Whether workbook `id` has version-history snapshots; true when they cannot be read (they may exist). */
    hasVersions: (id: string) => repository.listVersions(id).then(versions => versions.length > 0, () => true),
    /** Deletes one version-history snapshot of the current workbook. */
    deleteVersion: (key: WorkbookVersionKey) => repository.deleteVersion(current.entry.id, key),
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
        // Another tab deleted the workbook: this tab's session is the only copy left.
        let stored: StoredWorkbook;
        try {stored = await repository.get(id);}
        catch (error) {if (error instanceof WorkbookLibraryConflict) return local(); throw error;}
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
