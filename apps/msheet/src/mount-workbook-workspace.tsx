import {loadLegacyWorkbookSave} from "./browser-persistence/legacy-workbook-save";
import {loadPersistedDisplayLanguage, savePersistedDisplayLanguage} from "./store/display-language-persistence";
import type {WorkbookFileFormat} from "./workbook-file-formats";
import type {WorkbookFileNotice} from "./ui/WorkbookFileWarnings";
import {createWorkbookFileOpen} from "./workbook-file-open";
import {createWorkbookFileDownload} from "./workbook-file-download";
import {StrictMode} from "react";
import type {Root} from "react-dom/client";
import {WorkbookInteractionController} from "@msheet/interaction";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookWorkspace} from "./ui/WorkbookWorkspace";
import {IndexedDbPersistenceBackend, LocalStoragePersistenceBackend} from "./browser-persistence/backend";
import {openPersistedWorkbookSession, type WorkbookPersistenceState} from "./browser-persistence/workbook-session-persistence";
import {createPivotComputationWorkerExecutor} from "./workers/pivot-computation-worker-executor";
import {exportNativeWorkbookInWorker} from "./workers/native-export-worker";

/** Migration host saves native v2 separately, retaining the original legacy record. */
export async function mountWorkbookWorkspace(root: Root): Promise<() => void> {
  const report = (error: unknown) => console.error(error);
  const key = "workbook-runtime-v2-autosave";
  const backend = typeof indexedDB !== "undefined"
    ? new IndexedDbPersistenceBackend(indexedDB, key)
    : new LocalStoragePersistenceBackend(localStorage, key);
  const legacyBackend = typeof indexedDB !== "undefined"
    ? new IndexedDbPersistenceBackend(indexedDB)
    : new LocalStoragePersistenceBackend(localStorage, "msheet-data");
  let displayLanguage = loadPersistedDisplayLanguage();
  let state: WorkbookPersistenceState = "idle";
  let render = () => {};
  let disposed = false, generation = 0, opening = false, legacyMigrated = false;
  let fileNotice: WorkbookFileNotice | undefined;
  const persistence = await openPersistedWorkbookSession({backend,
    exportDocument: typeof Worker === "undefined" ? undefined : exportNativeWorkbookInWorker,
    createPivotExecutor: () => createPivotComputationWorkerExecutor(),
    createPreparationScheduler: createWorkbookPreparationScheduler,
    loadLegacy: () => loadLegacyWorkbookSave(legacyBackend, localStorage),
    runtime: {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, onError: report,
    onState: next => {state = next; queueMicrotask(() => {if (!disposed && !opening) render();});}});
  legacyMigrated = persistence.migratedLegacy;
  let session = persistence.session;
  let saveCopy = createWorkbookFileDownload(session, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  let controller = new WorkbookInteractionController(session, report);
  const files = createWorkbookFileOpen(persistence, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const openFile = async (file: File) => {
    opening = true;
    try {
      const replacement = await files.open(file);
      if (!replacement || disposed) return;
      controller.dispose(); session = replacement;
      controller = new WorkbookInteractionController(session, report);
      saveCopy = createWorkbookFileDownload(session, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
      fileNotice = {fileName: file.name, operation: "open", diagnostics: files.diagnostics};
      legacyMigrated = files.diagnostics.some(item => item.code === "legacy-native-migrated");
      generation++;
    } finally {opening = false; if (!disposed) render();}
  };
  const download = async (format: WorkbookFileFormat) => {
    const before = generation;
    const diagnostics = await saveCopy(format);
    if (disposed || before !== generation) return;
    fileNotice = {fileName: `Workbook.${format}`, operation: "save", diagnostics};
    render();
  };
  render = () => root.render(<StrictMode><div className="h-screen overflow-hidden">
    <WorkbookWorkspace displayLanguage={displayLanguage} onDisplayLanguageChange={language => {displayLanguage = language; savePersistedDisplayLanguage(language); render();}} legacyMigrated={legacyMigrated} key={generation} onOpenFile={openFile} session={session} controller={controller} persistenceState={state} onRetrySave={persistence.retry} onSaveCopy={() => download("msheet")} onDownloadXlsx={() => download("xlsx")} fileNotice={fileNotice} onError={report} />
  </div></StrictMode>);
  const beforeUnload = (event: BeforeUnloadEvent) => {
    if (state === "saving" || state === "error") {event.preventDefault(); event.returnValue = "";}
  };
  window.addEventListener("beforeunload", beforeUnload);
  render();
  return () => {
    if (disposed) return;
    disposed = true; window.removeEventListener("beforeunload", beforeUnload);
    files.dispose(); root.unmount(); controller.dispose(); persistence.dispose();
  };
}
import {createWorkbookPreparationScheduler} from "./browser-persistence/preparation-scheduler";
