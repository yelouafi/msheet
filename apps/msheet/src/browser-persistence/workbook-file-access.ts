/**
 * Disk files a library workbook is linked to (File System Access, Chromium only). The host and the UI use only this
 * interface; tests inject a strict in-memory fake. The browser implementation stays thin: it forwards to the handle.
 */

/** A stored file handle: a `FileSystemFileHandle` in the browser (structured-cloneable into IndexedDB). */
export interface WorkbookFileHandle {readonly name: string}
/** What the file looked like after msheet last read or wrote it; a difference means it changed on disk. */
export interface WorkbookFileFingerprint {readonly size: number; readonly lastModified: number}

export interface WorkbookFileAccess {
  /** The open picker; null when the user cancels it. Must be called from the user's click or key press. */
  pickOpen?(): Promise<{file: File; handle: WorkbookFileHandle} | null>;
  /** The save picker (for a .msheet file); null when the user cancels it. Must be called from the user's click or key press. */
  pickSave?(suggestedName: string): Promise<WorkbookFileHandle | null>;
  /**
   * A dropped item's file handle, or null without one (a folder, no browser support). Call it synchronously in the
   * `drop` handler: the item is unreadable once the event ends.
   */
  droppedHandle?(item: DataTransferItem): Promise<WorkbookFileHandle | null> | null;
  /** Read-write permission: queried, or requested (`request`, which needs the user's gesture and may prompt). */
  permission(handle: WorkbookFileHandle, request: boolean): Promise<boolean>;
  read(handle: WorkbookFileHandle): Promise<File>;
  /** Replaces the file's content; the original stays intact when this rejects. */
  write(handle: WorkbookFileHandle, bytes: Uint8Array): Promise<void>;
}

export const fileFingerprint = (file: Pick<File, "size" | "lastModified">): WorkbookFileFingerprint | null =>
  Number.isSafeInteger(file.size) && file.size >= 0 && Number.isFinite(file.lastModified) ? {size: file.size, lastModified: file.lastModified} : null;

/** Only native workbooks are linked: XLSX and CSV saves are lossy and must never overwrite the user's file. */
export const isLinkableWorkbookFile = (name: string) => /\.msheet$/i.test(name);

type PermissionMode = {mode: "readwrite"};
interface BrowserFileHandle extends WorkbookFileHandle {
  getFile(): Promise<File>;
  createWritable(): Promise<{write(data: Uint8Array): Promise<void>; close(): Promise<void>; abort(): Promise<void>}>;
  queryPermission(options: PermissionMode): Promise<PermissionState>;
  requestPermission(options: PermissionMode): Promise<PermissionState>;
}
interface BrowserPickers {
  showOpenFilePicker?(options: unknown): Promise<BrowserFileHandle[]>;
  showSaveFilePicker?(options: unknown): Promise<BrowserFileHandle>;
}

const READ_WRITE: PermissionMode = {mode: "readwrite"};
const OPEN_TYPES = [{description: "Workbooks", accept: {
  "application/octet-stream": [".msheet"],
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
  "text/csv": [".csv"], "text/tab-separated-values": [".tsv"],
}}];
const SAVE_TYPES = [{description: "msheet workbook", accept: {"application/octet-stream": [".msheet"]}}];
const cancelled = (error: unknown) => error instanceof DOMException && error.name === "AbortError";

/**
 * The browser's File System Access, or undefined where it is missing (no polyfill). A cancelled picker resolves null;
 * a failed write aborts the swap file so the original stays intact (never `keepExistingData`).
 */
export function createBrowserWorkbookFileAccess(scope: BrowserPickers & {FileSystemFileHandle?: {prototype: object}} = globalThis as never): WorkbookFileAccess | undefined {
  const pickers = scope;
  if (typeof pickers.showOpenFilePicker !== "function" || !scope.FileSystemFileHandle || !("createWritable" in scope.FileSystemFileHandle.prototype)) return undefined;
  const browser = (handle: WorkbookFileHandle) => handle as BrowserFileHandle;
  return {
    async pickOpen() {
      let handles: BrowserFileHandle[];
      try {handles = await pickers.showOpenFilePicker!({types: OPEN_TYPES, multiple: false});}
      catch (error) {if (cancelled(error)) return null; throw error;}
      const handle = handles[0];
      return handle ? {file: await handle.getFile(), handle} : null;
    },
    ...typeof pickers.showSaveFilePicker === "function" ? {
      // The picker starts before the first wait, inside the caller's gesture.
      async pickSave(suggestedName: string) {
        try {return await pickers.showSaveFilePicker!({suggestedName, types: SAVE_TYPES});}
        catch (error) {if (cancelled(error)) return null; throw error;}
      },
    } : {},
    droppedHandle(item) {
      const read = (item as DataTransferItem & {getAsFileSystemHandle?(): Promise<{kind: string} | null>}).getAsFileSystemHandle;
      if (typeof read !== "function") return null;
      return read.call(item).then(handle => handle?.kind === "file" ? handle as unknown as BrowserFileHandle : null, () => null);
    },
    // Not async: both calls start inside the caller's synchronous gesture handler (awaiting the query first would lose
    // the gesture). The query answers when permission is already granted; otherwise the request's answer counts. A
    // request for a granted permission never prompts.
    permission(handle, request) {
      const queried = browser(handle).queryPermission(READ_WRITE);
      if (!request) return queried.then(state => state === "granted");
      const requested = browser(handle).requestPermission(READ_WRITE).then(answer => answer === "granted");
      requested.catch(() => {}); // Unused when the query already answered "granted".
      return queried.then(state => state === "granted" || requested, () => requested);
    },
    read: handle => browser(handle).getFile(),
    async write(handle, bytes) {
      const writable = await browser(handle).createWritable();
      try {await writable.write(bytes); await writable.close();}
      catch (error) {
        try {await writable.abort();} catch { /* The swap file is discarded either way; report the write failure. */ }
        throw error;
      }
    },
  };
}
