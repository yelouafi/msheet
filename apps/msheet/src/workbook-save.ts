import type {WorkbookPersistenceState} from "./browser-persistence/workbook-session-persistence";
import type {WorkbookFileChangedChoice, WorkbookFileSaveResult} from "./browser-persistence/workbook-library-host";

/** What Save needs from the library host: its autosave state, retry and flush, the current session and its linked file. */
export interface WorkbookSaveHost {
  readonly state: WorkbookPersistenceState;
  readonly session: {snapshot(): {readonly pendingCommandCount: number; readonly editing?: unknown}};
  retry(): void;
  flush(): Promise<void>;
  readonly fileLink?: {readonly name: string; readonly upToDate: boolean} | null;
  requestFilePermission?(): Promise<boolean>;
  saveToFile?(confirmChanged: () => Promise<WorkbookFileChangedChoice>): Promise<WorkbookFileSaveResult>;
}

/** Save with a linked file: what happened to the file, named. */
export type WorkbookLinkedSaveResult = WorkbookFileSaveResult & {readonly fileName: string};
/** Save's outcome: whether everything is saved in this browser, or, for a linked workbook, the file's outcome. */
export type WorkbookSaveResult = boolean | WorkbookLinkedSaveResult;

/** The browser's persistent-storage request; undefined where the Storage API is missing. */
export const requestBrowserPersistentStorage = (): Promise<boolean> | undefined =>
  typeof navigator === "undefined" ? undefined : navigator.storage?.persist?.();

const keepFile = async (): Promise<WorkbookFileChangedChoice> => "cancel";

/**
 * Save (mod+S, File > Save) for an autosaving workbook, and the best-effort persistent-storage request.
 * `requestPersistence` asks at most once per page load (Save and a successful file open call it); a missing API, a
 * refusal and a rejection are all silent. `save` retries a failed autosave, waits for pending writes, and resolves
 * whether everything is saved: the state is "saved" and no command is still running. With a linked file it also writes
 * the file and resolves that outcome; `startFilePermission` must run first, synchronously in the user's gesture.
 */
export function createWorkbookSave(host: WorkbookSaveHost, requestPersistentStorage: () => Promise<boolean> | undefined = requestBrowserPersistentStorage) {
  let requested = false;
  const requestPersistence = () => {
    if (requested) return;
    requested = true;
    try {void requestPersistentStorage()?.catch(() => {});} catch { /* Best effort: storage stays as the browser keeps it. */ }
  };
  /**
   * Starts the linked file's permission request in the user's gesture, unless the file already holds everything and
   * nothing is waiting to be committed (`pendingDraft`: a draft the Save will commit first, such as the workbook name).
   */
  const startFilePermission = (pendingDraft = false) => {
    const link = host.fileLink, snapshot = host.session.snapshot();
    if (!link || !host.requestFilePermission) return;
    if (link.upToDate && !pendingDraft && !snapshot.editing && !snapshot.pendingCommandCount) return;
    void host.requestFilePermission();
  };
  const save = async (confirmChanged: () => Promise<WorkbookFileChangedChoice> = keepFile): Promise<WorkbookSaveResult> => {
    requestPersistence();
    if (host.state === "error") host.retry();
    const link = host.fileLink;
    if (link && host.saveToFile) {
      const result = await host.saveToFile(confirmChanged);
      // Relinked in another tab: the result names the file Save now targets.
      return {...result, fileName: result.status === "failed" && result.linkedTo !== undefined ? result.linkedTo : link.name};
    }
    await host.flush();
    return host.state === "saved" && host.session.snapshot().pendingCommandCount === 0;
  };
  return {save, requestPersistence, startFilePermission};
}
