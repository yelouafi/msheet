import type {WorkbookPersistenceState} from "./browser-persistence/workbook-session-persistence";

/** What Save needs from the library host: its autosave state, retry and flush, and the current session. */
export interface WorkbookSaveHost {
  readonly state: WorkbookPersistenceState;
  readonly session: {snapshot(): {readonly pendingCommandCount: number}};
  retry(): void;
  flush(): Promise<void>;
}

/** The browser's persistent-storage request; undefined where the Storage API is missing. */
export const requestBrowserPersistentStorage = (): Promise<boolean> | undefined =>
  typeof navigator === "undefined" ? undefined : navigator.storage?.persist?.();

/**
 * Save (mod+S, File > Save) for an autosaving workbook, and the best-effort persistent-storage request.
 * `requestPersistence` asks at most once per page load (Save and a successful file open call it); a missing API, a
 * refusal and a rejection are all silent. `save` retries a failed autosave, waits for pending writes, and resolves
 * whether everything is saved: the state is "saved" and no command is still running.
 */
export function createWorkbookSave(host: WorkbookSaveHost, requestPersistentStorage: () => Promise<boolean> | undefined = requestBrowserPersistentStorage) {
  let requested = false;
  const requestPersistence = () => {
    if (requested) return;
    requested = true;
    try {void requestPersistentStorage()?.catch(() => {});} catch { /* Best effort: storage stays as the browser keeps it. */ }
  };
  const save = async (): Promise<boolean> => {
    requestPersistence();
    if (host.state === "error") host.retry();
    await host.flush();
    return host.state === "saved" && host.session.snapshot().pendingCommandCount === 0;
  };
  return {save, requestPersistence};
}
