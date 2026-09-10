import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useId, useRef, useState} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import type {WorkbookInteractionResult} from "@msheet/interaction";

export function WorkbookSheetNameInput({session, sheetId, name, displayLanguage, onClose, onOutcome, onError}: {
  session: WorkbookSession; sheetId: string; name: string; displayLanguage?: DisplayLanguageSetting;
  onClose: (restoreFocus: boolean) => void; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const [draft, setDraft] = useState(name), [pending, setPending] = useState(false), [error, setError] = useState<string>();
  const input = useRef<HTMLInputElement>(null), busy = useRef(false), active = useMountedRef(), cancelled = useRef(false);
  const errorId = useId(), {t} = getUiStrings(displayLanguage);
  useEffect(() => {input.current?.focus(); input.current?.select();}, []);
  const commit = (restoreFocus: boolean) => {
    if (busy.current || cancelled.current) return;
    if (draft.trim() === name) {onClose(restoreFocus); return;}
    busy.current = true; setPending(true); setError(undefined);
    void session.execute({kind: "sheet.rename", sheetId, name: draft.trim()}).then(result => {
      if (!active.current) return;
      onOutcome(result);
      if (result.status === "rejected") setError(result.message);
      else if (result.status === "committed" || result.status === "unchanged") onClose(restoreFocus);
    }).catch(failure => {if (active.current) {setError(String(failure)); onError(failure);}})
      .finally(() => {busy.current = false; if (active.current) setPending(false);});
  };
  return <div className="flex max-w-64 flex-col">
    <input ref={input} aria-label={t("sheet.rename")} aria-invalid={!!error} aria-describedby={error ? errorId : undefined}
      className="h-9 w-36 rounded border border-green-600 bg-white px-2 text-sm" readOnly={pending} value={draft}
      onChange={event => setDraft(event.target.value)} onBlur={() => commit(false)} onKeyDown={event => {
        event.stopPropagation();
        if (event.nativeEvent.isComposing) return;
        if (event.key === "Enter") {event.preventDefault(); commit(true);}
        if (event.key === "Escape" && !busy.current) {event.preventDefault(); cancelled.current = true; onClose(true);}
      }} />
    {error ? <span id={errorId} role="alert" className="max-w-64 whitespace-normal text-xs text-red-700">{error}</span> : null}
  </div>;
}
