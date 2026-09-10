import {useMountedRef} from "./use-mounted-ref";
import {ToolbarFloatingContent} from "./WorkbookToolbar";
import {useRef, useState, type Ref} from "react";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookSaveCopyButton({saveCopy, displayLanguage, label, buttonRef, disabled}: {buttonRef?: Ref<HTMLButtonElement>; disabled?: boolean; label?: string; saveCopy: () => Promise<void>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), [busy, setBusy] = useState(false), [failed, setFailed] = useState(false);
  const pending = useRef(false), mounted = useMountedRef();
  const save = async () => {
    if (pending.current) return;
    pending.current = true; setBusy(true); setFailed(false);
    try {await saveCopy();}
    catch {if (mounted.current) setFailed(true);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <>
    <button ref={buttonRef} type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" disabled={busy || disabled} onClick={() => {void save();}}>{label ?? t("file.saveCopy")}</button>
    {failed ? <ToolbarFloatingContent><span role="alert" className="px-2 text-sm text-red-700">{t("file.saveCopyFailed")}</span></ToolbarFloatingContent> : null}
  </>;
}
