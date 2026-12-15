import {useRef, useState, type ReactNode} from "react";
import {MessageBanner, WorkbookMessageBanner} from "./WorkbookMessageBanner";
import type {MessageAreaItem} from "./WorkbookMessageArea";
import {workbookOpenRefusalReason} from "../workbook-open-error";
import {useMountedRef} from "./use-mounted-ref";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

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

/** Open a native or XLSX workbook. `run` clicks the hidden file input synchronously. Failures post a dismissible error. */
export function useWorkbookOpenFile({openFile, disabled = false, displayLanguage, returnFocusToGrid}: {
  openFile: (file: File) => Promise<void>; disabled?: boolean; displayLanguage?: DisplayLanguageSetting;
  returnFocusToGrid?: () => void;
}): WorkbookHostCommandHandle {
  const {t} = getUiStrings(displayLanguage), [busy, setBusy] = useState(false), [failure, setFailure] = useState<{name: string; error: unknown; id: number}>();
  const input = useRef<HTMLInputElement>(null), pending = useRef(false), mounted = useMountedRef(), failures = useRef(0);
  const open = async (file: File) => {
    if (pending.current) return;
    pending.current = true; setBusy(true); setFailure(undefined);
    try {await openFile(file);}
    catch (error) {if (mounted.current) setFailure({name: file.name, error, id: ++failures.current});}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  const notice: MessageAreaItem | null = failure ? {id: `open-failure:${failure.id}`, tier: "error", render: () =>
    <WorkbookMessageBanner tone="danger" name={failure.name} message={name => t("file.openRefusal", {name, reason: workbookOpenRefusalReason(failure.error, t)})}
      displayLanguage={displayLanguage} onDismiss={() => {setFailure(undefined); returnFocusToGrid?.();}} />} : null;
  const enabled = !busy && !disabled;
  return {enabled, busy, notice, run: () => {if (enabled) input.current?.click();}, view:
    <input ref={input} type="file" accept=".msheet,.xlsx" hidden data-testid="workbook-open-file"
      onChange={event => {const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) void open(file);}} />};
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
