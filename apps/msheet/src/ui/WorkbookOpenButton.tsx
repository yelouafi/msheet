import {workbookOpenErrorMessageKey} from "../workbook-open-error";
import {useMountedRef} from "./use-mounted-ref";
import {ToolbarFloatingContent} from "./WorkbookToolbar";
import {useRef, useState, type Ref} from "react";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookOpenButton({openFile, displayLanguage, buttonRef, disabled}: {buttonRef?: Ref<HTMLButtonElement>; disabled?: boolean; openFile: (file: File) => Promise<void>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), [busy, setBusy] = useState(false), [failure, setFailure] = useState<UiMessageKey>();
  const input = useRef<HTMLInputElement>(null), pending = useRef(false), mounted = useMountedRef();
  const open = async (file: File) => {
    if (pending.current) return;
    pending.current = true; setBusy(true); setFailure(undefined);
    try {await openFile(file);}
    catch (error) {if (mounted.current) {
      setFailure(workbookOpenErrorMessageKey(error));
    }}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <>
    <input ref={input} type="file" accept=".msheet,.xlsx" hidden data-testid="workbook-open-file" onChange={event => {const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) void open(file);}} />
    <button ref={buttonRef} type="button" disabled={busy || disabled} className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => input.current?.click()}>{t("file.openWorkbook")}</button>
    {failure ? <ToolbarFloatingContent><span role="alert" className="px-2 text-sm text-red-700">{t(failure)}</span></ToolbarFloatingContent> : null}
  </>;
}
