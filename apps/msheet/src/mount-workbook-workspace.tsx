import {getUiStrings} from "./ui/ui-messages";
import {loadPersistedDisplayLanguage, savePersistedDisplayLanguage} from "./store/display-language-persistence";
import type {WorkbookFileFormat} from "./workbook-file-formats";
import type {WorkbookFileNotice} from "./ui/WorkbookFileWarnings";
import {createWorkbookFileOpen} from "./workbook-file-open";
import {createWorkbookFileDownload} from "./workbook-file-download";
import {getWorkbookIdentity, reloadWorkbookIdentity, resetWorkbookIdentity, setWorkbookDisplayName, setOpenedWorkbookIdentity} from "./workbook-identity";
import {StrictMode} from "react";
import type {Root} from "react-dom/client";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookWorkspace} from "./ui/WorkbookWorkspace";
import {IndexedDbPersistenceBackend, LocalStoragePersistenceBackend} from "./browser-persistence/backend";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "./browser-persistence/workbook-session-persistence";
import {createPivotComputationWorkerExecutor} from "./workers/pivot-computation-worker-executor";
import {createNativeWorkbookExporter} from "./workers/native-export-worker";

/** Own the current native autosave and replace complete runtime sessions. */
export async function mountWorkbookWorkspace(root: Root): Promise<() => void> {
  const report = (error: unknown) => console.error(error);
  const key = "workbook-runtime-v2-autosave";
  const backend = typeof indexedDB !== "undefined"
    ? new IndexedDbPersistenceBackend(indexedDB, key)
    : new LocalStoragePersistenceBackend(localStorage, key);
  let displayLanguage = loadPersistedDisplayLanguage();
  let state: WorkbookPersistenceState = "idle";
  let render = () => {};
  let disposed = false, generation = 0, openGeneration = 0, opening = false, legacyMigrated = false;
  reloadWorkbookIdentity();
  let workbookName = getWorkbookIdentity().name ?? undefined;
  let fileNotice: WorkbookFileNotice | undefined;
  const exporter = typeof Worker === "undefined" ? undefined : createNativeWorkbookExporter();
  if (import.meta.env.DEV) performance.mark("msheet:persistence-open-start");
  const persistence = await openPersistedWorkbookSession({backend,
    exportDocument: exporter?.exportDocument,
    createPivotExecutor: () => createPivotComputationWorkerExecutor(),
    createPreparationScheduler: createWorkbookPreparationScheduler,
    scheduleDocumentPreparation: createWorkbookPreparationScheduler(),
    runtime: {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError: report,
    onState: next => {state = next; queueMicrotask(() => {if (!disposed && !opening) render();});}})
    .catch(error => {exporter?.dispose(); throw error;});
  if (import.meta.env.DEV) performance.mark("msheet:persistence-open-end");
  let session = persistence.session;
  const watchName = () => {
    let previous = session.snapshot().workbook.settings.workbookName;
    if (previous) {workbookName = previous; setWorkbookDisplayName(previous);}
    return session.subscribe(() => {
      const next = session.snapshot().workbook.settings.workbookName;
      if (next === previous) return;
      previous = next; workbookName = next ?? undefined; setWorkbookDisplayName(next);
      if (!disposed && !opening) render();
    });
  };
  let stopWatchingName = watchName();
  let controller = new WorkbookInteractionController(session, report);
  const files = createWorkbookFileOpen(persistence, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const adoptSession = (replacement: typeof session, name: string | undefined) => {
    stopWatchingName(); controller.dispose(); session = replacement; workbookName = name;
    controller = new WorkbookInteractionController(session, report);
    stopWatchingName = watchName();
    generation++;
  };
  const createNewWorkbook = () => {
    if (disposed) return;
    const replacement = persistence.createNewWorkbook();
    try {localStorage.removeItem("msheet-split-pane-preferences");} catch { /* Browser preferences are best effort. */ }
    files.cancelPending(); openGeneration++; opening = false;
    resetWorkbookIdentity();
    adoptSession(replacement, undefined);
    fileNotice = undefined; legacyMigrated = false;
    render();
  };
  const openFile = async (file: File) => {
    const request = ++openGeneration;
    opening = true;
    try {
      const replacement = await files.open(file);
      if (!replacement || disposed) return;
      setOpenedWorkbookIdentity(file.name);
      adoptSession(replacement, getWorkbookIdentity().name ?? undefined);
      fileNotice = {fileName: file.name, operation: "open", diagnostics: files.diagnostics};
      legacyMigrated = files.diagnostics.some(item => item.code === "legacy-native-migrated");
    } finally {if (request === openGeneration) {opening = false; if (!disposed) render();}}
  };
  const download = async (format: WorkbookFileFormat) => {
    const before = generation;
    const name = workbookName ?? getUiStrings(displayLanguage).t("workbook.untitled");
    const diagnostics = await createWorkbookFileDownload(session, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, undefined, name)(format);
    if (disposed || before !== generation) return;
    fileNotice = {fileName: `${name}.${format}`, operation: "save", diagnostics};
    render();
  };
  render = () => root.render(<StrictMode><div className="h-screen overflow-hidden print:h-auto print:overflow-visible">
    <WorkbookWorkspace workbookName={workbookName} onNewWorkbook={createNewWorkbook} displayLanguage={displayLanguage} onDisplayLanguageChange={language => {displayLanguage = language; savePersistedDisplayLanguage(language); render();}} legacyMigrated={legacyMigrated} key={generation} onOpenFile={openFile} session={session} controller={controller} persistenceState={state} onRetrySave={persistence.retry} onSaveCopy={() => download("msheet")} onDownloadXlsx={() => download("xlsx")} fileNotice={fileNotice} onError={report} />
  </div></StrictMode>);
  const beforeUnload = (event: BeforeUnloadEvent) => {
    if (state === "saving" || state === "error" || session.snapshot().pendingCommandCount > 0) {event.preventDefault(); event.returnValue = "";}
  };
  window.addEventListener("beforeunload", beforeUnload);
  if (import.meta.env.DEV) performance.mark("msheet:initial-render-requested");
  render();
  return () => {
    if (disposed) return;
    disposed = true; window.removeEventListener("beforeunload", beforeUnload);
    stopWatchingName(); files.dispose(); root.unmount(); controller.dispose(); persistence.dispose();
    void persistence.flush().finally(() => exporter?.dispose()).catch(report);
  };
}
import {createWorkbookPreparationScheduler} from "./browser-persistence/preparation-scheduler";
