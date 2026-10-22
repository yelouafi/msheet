import {useRef, useState, type ReactNode} from "react";
import {createPortal} from "react-dom";
import {WorkbookMessageBanner} from "./WorkbookMessageBanner";
import {workbookOpenRefusalReason} from "../workbook-open-error";
import {useMountedRef} from "./use-mounted-ref";
import {InlineError} from "./kit/InlineError";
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
  /** The file input and the feedback this command shows; mount it once, outside any collapsible control. */
  readonly view: ReactNode;
}

/** Open a native or XLSX workbook. `run` clicks the hidden file input synchronously. Failures show a dismissible banner. */
export function useWorkbookOpenFile({openFile, disabled = false, displayLanguage, returnFocusToGrid, messageHost}: {
  openFile: (file: File) => Promise<void>; disabled?: boolean; displayLanguage?: DisplayLanguageSetting;
  returnFocusToGrid?: () => void; messageHost?: HTMLElement | null;
}): WorkbookHostCommandHandle {
  const {t} = getUiStrings(displayLanguage), [busy, setBusy] = useState(false), [failure, setFailure] = useState<{name: string; error: unknown}>();
  const input = useRef<HTMLInputElement>(null), pending = useRef(false), mounted = useMountedRef();
  const open = async (file: File) => {
    if (pending.current) return;
    pending.current = true; setBusy(true); setFailure(undefined);
    try {await openFile(file);}
    catch (error) {if (mounted.current) setFailure({name: file.name, error});}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  const banner = failure ? <WorkbookMessageBanner name={failure.name} message={name => t("file.openRefusal", {name, reason: workbookOpenRefusalReason(failure.error, t)})}
    displayLanguage={displayLanguage} onDismiss={() => {setFailure(undefined); returnFocusToGrid?.();}} /> : null;
  const enabled = !busy && !disabled;
  return {enabled, busy, run: () => {if (enabled) input.current?.click();}, view: <>
    <input ref={input} type="file" accept=".msheet,.xlsx" hidden data-testid="workbook-open-file"
      onChange={event => {const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) void open(file);}} />
    {banner ? messageHost ? createPortal(banner, messageHost) : banner : null}
  </>};
}

/** Save a copy or download: one save at a time; a failure shows an alert until the next attempt. */
export function useWorkbookSaveCopy({saveCopy, disabled = false, displayLanguage}: {
  saveCopy: () => Promise<void>; disabled?: boolean; displayLanguage?: DisplayLanguageSetting;
}): WorkbookHostCommandHandle {
  const {t} = getUiStrings(displayLanguage), [busy, setBusy] = useState(false), [failed, setFailed] = useState(false);
  const pending = useRef(false), mounted = useMountedRef();
  const save = async () => {
    if (pending.current) return;
    pending.current = true; setBusy(true); setFailed(false);
    try {await saveCopy();}
    catch {if (mounted.current) setFailed(true);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  const enabled = !busy && !disabled;
  return {enabled, busy, run: () => {if (enabled) void save();},
    view: failed ? <InlineError className="px-3 py-1">{t("file.saveCopyFailed")}</InlineError> : null};
}
