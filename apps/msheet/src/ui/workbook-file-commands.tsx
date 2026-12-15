import {useRef, useState, type ReactNode} from "react";
import {MessageBanner, WorkbookMessageBanner} from "./WorkbookMessageBanner";
import type {MessageAreaItem} from "./WorkbookMessageArea";
import {UNSUPPORTED_FILE_TYPE, workbookOpenRefusalReason} from "../workbook-open-error";
import {useMountedRef} from "./use-mounted-ref";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import type {WorkbookFileHandle} from "../browser-persistence/workbook-file-access";

/**
 * A host command owned by the app: menus, the command finder and shortcuts call `run` from the user's click or key
 * press, so a browser effect that needs a user gesture (a file picker) runs synchronously inside it.
 */
export interface WorkbookHostCommandHandle {
  readonly enabled: boolean;
  readonly busy: boolean;
  run(): void;
  /** The command's file input, if any; mount it once, outside any collapsible control. */
  readonly view: ReactNode;
  /** The command's failure for the message area, until dismissed or the next attempt. */
  readonly notice: MessageAreaItem | null;
}

/** A CSV or TSV file, by extension or type: Open hands it to the delimited-text import. */
export const isDelimitedTextFile = (file: Pick<File, "name" | "type">) =>
  /\.(csv|tsv)$/i.test(file.name) || file.type === "text/csv" || file.type === "text/tab-separated-values";

/**
 * Passed to the open handler: with a file chosen from several dropped files, how many were dropped; with a file from
 * the browser's file picker, its handle (the workbook can then be saved back to it).
 */
export interface WorkbookOpenFileOptions {readonly droppedFiles?: number; readonly handle?: WorkbookFileHandle}

/** Open… as a host command, plus the entry point for files dropped on the window. */
export interface WorkbookOpenFileHandle extends WorkbookHostCommandHandle {
  /**
   * Dropped files: opens the first one Open… accepts by extension exactly as if it had been picked (`unsupported` marks
   * entries that are not files, such as folders). With none, the open-refusal banner names the first. Returns the file
   * opened, or null when nothing opens (also while the command is unavailable). With its handle in `handles` (read
   * during the drop), a dropped .msheet opens linked, as from the file picker.
   */
  openDropped(files: readonly File[], unsupported?: ReadonlySet<File>, handles?: ReadonlyMap<File, Promise<WorkbookFileHandle | null>>): File | null;
}

/**
 * Open a native or XLSX workbook. `run` clicks the hidden file input synchronously, or, with `pickOpen`, starts the
 * browser's file picker synchronously (a cancelled picker does nothing). Failures post a dismissible error.
 * With `importDelimitedText`, the picker also accepts CSV/TSV files and hands them to it (Import CSV/TSV's preview).
 */
export function useWorkbookOpenFile({openFile, pickOpen, importDelimitedText, disabled = false, displayLanguage, returnFocusToGrid, onDroppedPreview}: {
  openFile: (file: File, options?: WorkbookOpenFileOptions) => Promise<void>;
  pickOpen?: () => Promise<{file: File; handle: WorkbookFileHandle} | null>;
  /** Shows the import preview for a CSV/TSV file; resolves whether the preview opened (a read or parse error posts its own notice). */
  importDelimitedText?: (file: File) => Promise<boolean>; disabled?: boolean;
  displayLanguage?: DisplayLanguageSetting; returnFocusToGrid?: () => void;
  /** The first of several dropped files, `name`, reached the CSV/TSV preview: `count` files were dropped. */
  onDroppedPreview?: (count: number, name: string) => void;
}): WorkbookOpenFileHandle {
  const {t} = getUiStrings(displayLanguage), [busy, setBusy] = useState(false), [failure, setFailure] = useState<{name: string; error: unknown; id: number}>();
  const input = useRef<HTMLInputElement>(null), pending = useRef(false), mounted = useMountedRef(), failures = useRef(0);
  const open = async (file: File, options?: WorkbookOpenFileOptions, handle?: Promise<WorkbookFileHandle | null>) => {
    if (pending.current) return;
    pending.current = true; setBusy(true); setFailure(undefined);
    try {
      // A dropped file's handle: without one (none, or it could not be read) the file opens unlinked.
      const resolved = handle && await handle.catch(() => null);
      await openFile(file, resolved ? {...options, handle: resolved} : options);
    }
    catch (error) {if (mounted.current) setFailure({name: file.name, error, id: ++failures.current});}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  // A picked or dropped file: CSV/TSV goes to the import preview, everything else to the workbook open. Reaching the
  // preview clears an earlier refusal, as starting a workbook open does.
  const accept = (file: File, options?: WorkbookOpenFileOptions, handle?: Promise<WorkbookFileHandle | null>) => {
    if (!importDelimitedText || !isDelimitedTextFile(file)) {void open(file, options, handle); return;}
    void importDelimitedText(file).then(previewed => {
      if (!previewed || !mounted.current) return;
      setFailure(undefined);
      if (options?.droppedFiles) onDroppedPreview?.(options.droppedFiles, file.name);
    });
  };
  const notice: MessageAreaItem | null = failure ? {id: `open-failure:${failure.id}`, tier: "error", render: () =>
    <WorkbookMessageBanner tone="danger" name={failure.name} message={name => t("file.openRefusal", {name, reason: workbookOpenRefusalReason(failure.error, t)})}
      displayLanguage={displayLanguage} onDismiss={() => {setFailure(undefined); returnFocusToGrid?.();}} />} : null;
  const enabled = !busy && !disabled;
  const openable = (name: string) => /\.(msheet|xlsx)$/i.test(name) || !!importDelimitedText && /\.(csv|tsv)$/i.test(name);
  const pick = (picker: NonNullable<typeof pickOpen>) => {
    let picking: ReturnType<typeof picker>;
    try {picking = picker();} catch (error) {picking = Promise.reject(error);}
    void picking.then(picked => {if (picked && mounted.current) accept(picked.file, {handle: picked.handle});},
      error => {if (mounted.current) setFailure({name: t("file.pickedFileName"), error, id: ++failures.current});});
  };
  return {enabled, busy, notice, run: () => {if (!enabled) return; if (pickOpen) pick(pickOpen); else input.current?.click();}, openDropped: (files, unsupported, handles) => {
    if (!enabled || pending.current || !files.length) return null;
    const file = files.find(file => !unsupported?.has(file) && openable(file.name));
    if (!file) {setFailure({name: files[0].name, error: UNSUPPORTED_FILE_TYPE, id: ++failures.current}); return null;}
    accept(file, files.length > 1 ? {droppedFiles: files.length} : undefined, handles?.get(file));
    return file;
  }, view:
    <input ref={input} type="file" accept={importDelimitedText ? ".msheet,.xlsx,.csv,.tsv,text/csv,text/tab-separated-values" : ".msheet,.xlsx"}
      hidden data-testid="workbook-open-file" onChange={event => {
        const file = event.currentTarget.files?.[0]; event.currentTarget.value = "";
        if (file) accept(file);
      }} />};
}

/** Save a copy or download: one save at a time; a failure posts an error until dismissed or the next attempt. */
export function useWorkbookSaveCopy({saveCopy, disabled = false, displayLanguage, noticeKey = "save-copy"}: {
  saveCopy: () => Promise<void>; disabled?: boolean; displayLanguage?: DisplayLanguageSetting; noticeKey?: string;
}): WorkbookHostCommandHandle {
  const {t} = getUiStrings(displayLanguage), [busy, setBusy] = useState(false), [failed, setFailed] = useState(0);
  const pending = useRef(false), mounted = useMountedRef(), failures = useRef(0);
  const save = async () => {
    if (pending.current) return;
    pending.current = true; setBusy(true); setFailed(0);
    try {await saveCopy();}
    catch {if (mounted.current) setFailed(++failures.current);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  const enabled = !busy && !disabled;
  const notice: MessageAreaItem | null = failed ? {id: `${noticeKey}-failure:${failed}`, tier: "error", render: () =>
    <MessageBanner tone="danger" dismissLabel={t("feedback.dismiss")} onDismiss={() => setFailed(0)}>{t("file.saveCopyFailed")}</MessageBanner>} : null;
  return {enabled, busy, notice, run: () => {if (enabled) void save();}, view: null};
}
