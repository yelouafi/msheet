import type {ChooseWorkbookReopen} from "./ui/WorkbookReopenDialog";
import type {WorkbookOpenFileOptions} from "./ui/workbook-file-commands";
import {workbookNoticeReason} from "./workbook-open-error";
import {getUiStrings} from "./ui/ui-messages";
import {workbookFileStem, workbookLibraryLabel} from "./ui/workbook-library-label";
import {loadPersistedDisplayLanguage, loadPersistedUiSettings, savePersistedDefaultWorkbookSettings, savePersistedDisplayLanguage} from "./store/display-language-persistence";
import {createWorkbookFileFormats, type WorkbookFileFormat} from "./workbook-file-formats";
import type {WorkbookFileNotice} from "./ui/WorkbookFileWarnings";
import type {WorkbookVersionHistoryControls} from "./ui/WorkbookVersionHistoryDialog";
import {downloadBytes} from "./workbook-file-download";
import {StrictMode} from "react";
import {installFileDragGuard} from "./file-drag-guard";
import type {Root} from "react-dom/client";
import {flushSync} from "react-dom";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookWorkspaceFrame} from "./ui/WorkbookWorkspaceFrame";
import {WorkbookWorkspace} from "./ui/WorkbookWorkspace";
import {IndexedDbWorkbookLibrary} from "./browser-persistence/workbook-library";
import {openWorkbookLibraryHost} from "./browser-persistence/workbook-library-host";
import {createPivotComputationWorkerExecutor} from "./workers/pivot-computation-worker-executor";
import {createNativeWorkbookExporter} from "./workers/native-export-worker";
import {createWorkbookPreparationScheduler} from "./browser-persistence/preparation-scheduler";
import {createWorkbookSave, requestBrowserPersistentStorage} from "./workbook-save";
import {createWorkbookTabPresence, type WorkbookTabLocks} from "./browser-persistence/workbook-tab-presence";
import {createBrowserWorkbookFileAccess, type WorkbookFileAccess, type WorkbookFileHandle} from "./browser-persistence/workbook-file-access";

export interface MountWorkbookWorkspaceOptions {
  /**
   * Asks the browser to keep this origin's storage (`navigator.storage.persist()`): best effort, at most once per page
   * load, on an explicit Save or after a file opens. A missing API, a refusal and a rejection are all silent.
   */
  readonly requestPersistentStorage?: () => Promise<boolean> | undefined;
  /**
   * The Web Locks of this origin (`navigator.locks`): each open workbook holds one, so a tab opening a workbook another
   * tab has open warns about it. Without them the warning is off.
   */
  readonly tabLocks?: WorkbookTabLocks;
  /**
   * File System Access (`showOpenFilePicker` and file handles, Chromium): Open…, a drop and Save as… then link a .msheet
   * file and Save writes it back. Defaults to the browser's where it has one; null turns it off.
   */
  readonly fileAccess?: WorkbookFileAccess | null;
}

/** Own the browser library and replace complete runtime sessions when opening a workbook. */
export async function mountWorkbookWorkspace(root: Root, {requestPersistentStorage = requestBrowserPersistentStorage, tabLocks = globalThis.navigator?.locks,
  fileAccess = createBrowserWorkbookFileAccess()}: MountWorkbookWorkspaceOptions = {}): Promise<() => void> {
  // Before the first wait: file drags are cancelled on every screen this mount shows (main.tsx also keeps one for the page).
  const releaseDragGuard = installFileDragGuard();
  const report = (error: unknown) => console.error(error);
  let displayLanguage = loadPersistedDisplayLanguage();
  const storageUnavailable = (catalog = false) => {
    const {t} = getUiStrings(displayLanguage);
    root.render(<StrictMode><div className="flex h-screen items-center justify-center bg-surface p-6" role="alert">
      <div className="max-w-lg space-y-3">
        <h1 className="text-lg font-semibold">{t(catalog ? "startup.libraryUnavailableTitle" : "startup.storageUnavailableTitle")}</h1>
        <p className="text-sm text-fg-secondary">{t(catalog ? "startup.libraryUnavailable" : "startup.storageUnavailable")}</p>
        <button type="button" className="rounded bg-accent px-3 py-1.5 text-sm text-accent-fg hover:bg-accent-hover" onClick={() => window.location.reload()}>{t("startup.reload")}</button>
      </div>
    </div></StrictMode>);
    return () => {releaseDragGuard(); root.unmount();};
  };
  if (typeof indexedDB === "undefined") return storageUnavailable();
  const repository = new IndexedDbWorkbookLibrary(indexedDB);
  let disposed = false, generation = 0;
  let fileNotice: WorkbookFileNotice | undefined;
  const exporter = typeof Worker === "undefined" ? undefined : createNativeWorkbookExporter();
  if (import.meta.env.DEV) performance.mark("msheet:persistence-open-start");
  const host = await openWorkbookLibraryHost(repository, {
    newWorkbookSettings: () => loadPersistedUiSettings().defaultWorkbookSettings,
    exportDocument: exporter?.exportDocument,
    createPivotExecutor: () => createPivotComputationWorkerExecutor(),
    createPreparationScheduler: createWorkbookPreparationScheduler,
    scheduleDocumentPreparation: createWorkbookPreparationScheduler(),
    runtime: {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError: report, fileAccess: fileAccess ?? undefined,
  }).catch(error => {exporter?.dispose(); report(error); return null;});
  if (!host) return storageUnavailable(true);
  if (import.meta.env.DEV) performance.mark("msheet:persistence-open-end");
  let session = host.session;
  // "Also open in another tab": posted (a new id) once per adopted workbook while another tab holds its lock, cleared
  // when this tab takes the lock over or the user dismisses it.
  let otherTabWarning: {id: number} | undefined, otherTabWarnings = 0;
  const syncOtherTabWarning = () => {
    if (!presence.shared) otherTabWarning = undefined;
    else otherTabWarning ??= {id: ++otherTabWarnings};
  };
  const presence = createWorkbookTabPresence(tabLocks, () => {syncOtherTabWarning(); render();}, window);
  presence.hold(host.entry.id);
  let controller = new WorkbookInteractionController(session, report);
  const formats = createWorkbookFileFormats({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const {save: saveNow, requestPersistence, startFilePermission} = createWorkbookSave(host, requestPersistentStorage);
  const save: typeof saveNow = async confirmChanged => {const result = await saveNow(confirmChanged); return disposed ? false : result;};
  // A picker that failed other than by being cancelled is not used again this page load: Open… goes back to the file
  // input (the failure itself is reported like any open failure).
  let pickerFailed = false;
  const pickOpenFile = fileAccess?.pickOpen && (async () => {
    try {return await fileAccess.pickOpen!();}
    catch (error) {pickerFailed = true; render(); throw error;}
  });
  // Save as… .msheet through the save picker, started synchronously in the user's click. A picker that failed other
  // than by being cancelled is not used again this page load: Save as… downloads instead.
  let savePickerFailed = false;
  const saveToNewFile = fileAccess?.pickSave && ((suggestedName: string) => {
    let picking: Promise<WorkbookFileHandle | null>;
    try {picking = fileAccess.pickSave!(suggestedName);} catch (error) {picking = Promise.reject(error);}
    return picking.then(async handle => {
      if (!handle) return null;
      const {linked} = await host.saveToNewFile(handle);
      return {fileName: handle.name, linked};
    }, error => {savePickerFailed = true; render(); throw error;});
  });
  const droppedFileHandle = fileAccess?.droppedHandle && ((item: DataTransferItem) => fileAccess.droppedHandle!(item));
  /** A workbook's name, else its file name without the extension, else "Untitled spreadsheet". */
  const label = (name: string | null | undefined, fileName: string | null | undefined) =>
    workbookLibraryLabel({name: name ?? null, fileName: fileName ?? null}, getUiStrings(displayLanguage).t("workbook.untitled"));
  const name = () => label(session.snapshot().workbook.settings.workbookName, host.entry.fileName);
  /** Downloads a library workbook; `name` (without the extension) replaces the name derived from the workbook. */
  const download = async (format: WorkbookFileFormat, id = host.entry.id, name?: string) => {
    if (format === "msheet") {
      const bytes = await host.bytes(id);
      const entry = id === host.entry.id ? host.entry : (await host.list()).find(entry => entry.id === id);
      const fileName = name ?? label(id === host.entry.id ? session.snapshot().workbook.settings.workbookName : entry?.name, entry?.fileName);
      const adapter = await formats(format);
      downloadBytes(bytes, `${fileName}.msheet`, adapter.format.mimeType);
      if (disposed || host.entry.id !== id) return;
      fileNotice = {fileName: `${fileName}.msheet`, operation: "save", diagnostics: []}; render();
      return;
    }
    const document = await host.document(id);
    const entry = id === host.entry.id ? host.entry : (await host.list()).find(entry => entry.id === id);
    const fileName = name ?? label(document.settings.workbookName, entry?.fileName);
    const adapter = await formats(format), {bytes, diagnostics} = await adapter.export(document);
    downloadBytes(bytes, `${fileName}.${format}`, adapter.format.mimeType);
    if (disposed || host.entry.id !== id) return;
    fileNotice = {fileName: `${fileName}.${format}`, operation: "save", diagnostics}; render();
  };
  const openFile = async (file: File, choose: ChooseWorkbookReopen, options?: WorkbookOpenFileOptions) => {
    // Save a pending edit first so a match on the current workbook carries its up-to-date version.
    await host.flush();
    const matches = (await host.list()).filter(entry => (entry.source?.name ?? entry.fileName)?.toLowerCase() === file.name.toLowerCase())
      .sort((a, b) => b.updatedAt - a.updatedAt || a.id.localeCompare(b.id));
    if (disposed) return;
    const match = matches[0];
    // Replacing the saved copy also deletes its version history: the choice says so when there is one, or may be one.
    const hasVersions = match ? await repository.listVersions(match.id).then(versions => versions.length > 0, () => true) : false;
    const choice = match ? await choose({entry: match, fileName: file.name, hasVersions,
      exact: match.source?.name === file.name && match.source.size === file.size && match.source.lastModified === file.lastModified}) : "both";
    if (disposed || choice === "cancel") return;
    if (choice === "open") {
      if (match.id !== host.entry.id) await host.open(match.id);
      if (disposed) return;
      // Opened with a handle: the saved copy is now linked to that file (Save asks first unless it is the same file).
      // A failure is reported to the user with the file Save still writes.
      let relinkFailed: {target: string | null} | undefined;
      if (options?.handle && host.entry.id === match.id) {
        try {await host.relinkFile(options.handle);} catch (error) {report(error); relinkFailed = {target: host.fileLink?.name ?? null};}
        if (disposed) return;
      }
      fileNotice = {fileName: file.name, operation: "switch", diagnostics: [], ...(options?.droppedFiles ? {droppedFiles: options.droppedFiles} : {}),
        ...(relinkFailed ? {relinkFailed} : {})}; render();
      return;
    }
    const handle = options?.handle;
    const replacement = choice === "replace" ? await host.importReplacing(file, match.id, match.version, {handle}) : undefined;
    const diagnostics = choice === "replace" ? replacement?.diagnostics ?? null : await host.import(file, {handle});
    if (disposed) return;
    if (diagnostics === null) {fileNotice = {fileName: file.name, operation: "cancel", diagnostics: []}; render(); return;}
    fileNotice = {fileName: file.name, operation: "open", diagnostics, ...(replacement?.removalError != null ? {replacementRemovalFailed: true} : {}),
      ...(options?.droppedFiles ? {droppedFiles: options.droppedFiles} : {})}; render();
    requestPersistence();
  };
  // Make a copy: the copy of the current workbook becomes current; its notice names it.
  const makeCopy = async () => {
    const copyName = getUiStrings(displayLanguage).t("library.copyName", {name: name()});
    await host.duplicate(host.entry.id, copyName);
    if (disposed) return;
    fileNotice = {fileName: copyName, operation: "copy", diagnostics: []}; render();
  };
  // File > Version history…: restoring announces the version restored; opening one as a copy announces the copy.
  const versionHistory = (): WorkbookVersionHistoryControls => ({currentVersion: host.entry.version, workbookName: name(), list: host.listVersions,
    remove: host.deleteVersion,
    async restore(key, savedAt) {
      await host.restoreVersion(key);
      if (!disposed) {fileNotice = {fileName: savedAt, operation: "restore", diagnostics: []}; render();}
    },
    async openAsCopy(key, copyName) {
      await host.openVersionAsCopy(key, copyName);
      if (!disposed) {fileNotice = {fileName: copyName, operation: "copy", diagnostics: []}; render();}
    }});
  const render = () => {
    if (disposed) return;
    if (session !== host.session) {
      controller.dispose(); session = host.session;
      controller = new WorkbookInteractionController(session, report);
      generation++; fileNotice = undefined;
      presence.hold(host.entry.id); otherTabWarning = undefined; syncOtherTabWarning();
    }
    root.render(<StrictMode><WorkbookWorkspaceFrame busy={host.busy} progress={host.progress} onCancel={host.canCancelOpen ? host.cancelOpen : undefined} displayLanguage={displayLanguage}>
      <WorkbookWorkspace position={host.position} workbookName={name()} workbookId={host.entry.id} onNewWorkbook={() => host.create()}
        library={{activeId: host.entry.id, list: host.list, open: id => host.open(id), rename: host.rename,
          duplicate: host.duplicate, remove: host.remove, download: id => download("msheet", id), reloadSaved: host.reloadSaved, saveAsNew: host.saveAsNew,
          linkedIds: host.linkedIds}}
        displayLanguage={displayLanguage} onDisplayLanguageChange={language => {displayLanguage = language; savePersistedDisplayLanguage(language); render();}}
        onSaveDefaultWorkbookSettings={savePersistedDefaultWorkbookSettings}
        key={generation} onOpenFile={openFile} session={session} controller={controller} persistenceState={host.busy && !host.opening ? "saving" : host.state}
        onRetrySave={() => host.retry()} onSave={save} onSaveGesture={startFilePermission} fileLink={host.fileLink}
        pickOpenFile={pickerFailed ? undefined : pickOpenFile} droppedFileHandle={droppedFileHandle}
        saveToNewFile={savePickerFailed ? undefined : saveToNewFile} onUnlinkFile={host.fileLink ? async () => {await host.unlinkFile();} : undefined} onSaveCopy={fileName => download("msheet", undefined, fileName)}
        onDownloadXlsx={fileName => download("xlsx", undefined, fileName)} onMakeCopy={makeCopy}
        workbookFileName={host.entry.source?.name ?? host.entry.fileName} fileNotice={fileNotice}
        otherTabWarning={otherTabWarning && {id: otherTabWarning.id, onDismiss: () => {otherTabWarning = undefined; render();}}}
        versionHistory={versionHistory()}
        historyWarning={host.historyWarning ? {id: host.historyWarning.id, onDismiss: host.dismissHistoryWarning} : undefined}
        unopenableNotice={host.unopenable ? {
          name: host.unopenable.entry.name ?? (host.unopenable.entry.fileName === null ? undefined : workbookFileStem(host.unopenable.entry.fileName)),
          reason: workbookNoticeReason(host.unopenable.error, getUiStrings(displayLanguage).t), onDismiss: () => host.dismissUnopenable(), onDownload: host.unopenableBytes() ? () => {
          const stored = host.unopenable;
          if (stored) void download("msheet", stored.entry.id).catch(report);
        } : undefined} : undefined} onError={report} />
    </WorkbookWorkspaceFrame></StrictMode>);
  };
  // Leave React event/effect stacks before rendering. Lock transitions must
  // commit in this microtask, before the host can resume into file I/O.
  let wasBusy = host.busy;
  const stop = host.subscribe(() => {
    const lockChanged = wasBusy !== host.busy; wasBusy = host.busy;
    queueMicrotask(() => {if (lockChanged) flushSync(render); else render();});
  });
  const beforeUnload = (event: BeforeUnloadEvent) => {
    host.flushPosition();
    if (host.busy || host.state === "saving" || host.state === "error" || session.snapshot().pendingCommandCount > 0) {event.preventDefault(); event.returnValue = "";}
  };
  window.addEventListener("beforeunload", beforeUnload);
  const flushPosition = () => host.flushPosition();
  const visibility = () => {if (document.visibilityState === "hidden") flushPosition();};
  window.addEventListener("pagehide", flushPosition);
  document.addEventListener("visibilitychange", visibility);
  if (import.meta.env.DEV) performance.mark("msheet:initial-render-requested");
  render();
  return () => {
    if (disposed) return;
    disposed = true; releaseDragGuard(); window.removeEventListener("beforeunload", beforeUnload);
    window.removeEventListener("pagehide", flushPosition); document.removeEventListener("visibilitychange", visibility);
    stop(); root.unmount(); controller.dispose(); host.dispose(); presence.dispose();
    void host.flush().finally(() => exporter?.dispose()).catch(report);
  };
}
