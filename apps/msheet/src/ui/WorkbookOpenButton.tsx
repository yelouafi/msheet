import {WorkbookMessageBanner} from "./WorkbookMessageBanner";
import {workbookOpenRefusalReason} from "../workbook-open-error";
import {useMountedRef} from "./use-mounted-ref";
import {ToolbarFloatingContent} from "./WorkbookToolbar";
import {createPortal} from "react-dom";
import {useRef, useState, type Ref} from "react";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookOpenButton({openFile, displayLanguage, buttonRef, disabled, returnFocusToGrid, messageHost}: {messageHost?: HTMLElement | null; returnFocusToGrid?: () => void; buttonRef?: Ref<HTMLButtonElement>; disabled?: boolean; openFile: (file: File) => Promise<void>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), [busy, setBusy] = useState(false), [failure, setFailure] = useState<{name: string; error: unknown}>();
  const input = useRef<HTMLInputElement>(null), pending = useRef(false), mounted = useMountedRef();
  const open = async (file: File) => {
    if (pending.current) return;
    pending.current = true; setBusy(true); setFailure(undefined);
    try {await openFile(file);}
    catch (error) {if (mounted.current) {
      setFailure({name: file.name, error});
    }}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  const banner = failure ? <WorkbookMessageBanner name={failure.name} message={name => t("file.openRefusal", {name, reason: workbookOpenRefusalReason(failure.error, t)})}
    displayLanguage={displayLanguage} onDismiss={() => {setFailure(undefined); returnFocusToGrid?.();}} /> : null;
  return <>
    <input ref={input} type="file" accept=".msheet,.xlsx" hidden data-testid="workbook-open-file" onChange={event => {const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) void open(file);}} />
    <button ref={buttonRef} type="button" disabled={busy || disabled} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => input.current?.click()}>{t("file.openWorkbook")}</button>
    {banner ? messageHost ? createPortal(banner, messageHost) : <ToolbarFloatingContent>{banner}</ToolbarFloatingContent> : null}
  </>;
}
