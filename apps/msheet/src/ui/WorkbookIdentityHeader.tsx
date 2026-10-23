import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";

/** The session owns the name and qualifier rewrite; this component owns the input draft. */
export function WorkbookIdentityHeader({session, workbookName, displayLanguage, onError}: {
  session: WorkbookSession; workbookName?: string; displayLanguage?: DisplayLanguageSetting;
  onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const {t} = getUiStrings(displayLanguage);
  const name = snapshot.workbook.settings.workbookName ?? workbookName ?? t("workbook.untitled");
  const [editing, setEditing] = useState(false), [draft, setDraft] = useState(name);
  const [pending, setPending] = useState(false), [error, setError] = useState<string>();
  const input = useRef<HTMLInputElement>(null), button = useRef<HTMLButtonElement>(null);
  const busy = useRef(false), active = useMountedRef(), cancelled = useRef(false);
  useEffect(() => {if (editing) {input.current?.focus(); input.current?.select();}}, [editing]);
  const finish = (restoreFocus: boolean) => {
    setEditing(false);
    if (restoreFocus) requestAnimationFrame(() => {if (active.current) button.current?.focus();});
  };
  const commit = (restoreFocus: boolean) => {
    if (busy.current || cancelled.current) return;
    const next = draft.trim() || t("workbook.untitled");
    if (next === name) {finish(restoreFocus); return;}
    busy.current = true; setPending(true); setError(undefined);
    void session.execute({kind: "workbook.setSettings", settings: {workbookName: next}}).then(result => {
      if (!active.current) return;
      if (result.status === "rejected") {setError(result.message); return;}
      if (result.status === "committed" || result.status === "unchanged") finish(restoreFocus);
    }).catch(failure => {if (active.current) {setError(String(failure)); onError(failure);}})
      .finally(() => {busy.current = false; if (active.current) setPending(false);});
  };
  return <header className="flex min-h-9 shrink-0 flex-wrap items-center gap-2 border-b border-border bg-surface px-2.5 py-1">
    <span aria-hidden className="flex h-6 w-6 shrink-0 items-center justify-center rounded-md bg-accent text-xs font-bold text-accent-fg">M</span>
    {editing ? <input ref={input} data-testid="workbook-name-input" aria-label={t("workbook.name")}
      aria-invalid={!!error} aria-describedby={error ? "workbook-name-error" : undefined} readOnly={pending} value={draft}
      className="h-7 min-w-0 max-w-[360px] flex-1 rounded border border-accent px-2 text-sm"
      onChange={event => setDraft(event.target.value)} onBlur={() => commit(false)}
      onKeyDown={event => {
        if (event.nativeEvent.isComposing) return;
        if (event.key === "Enter") {event.preventDefault(); commit(true);}
        if (event.key === "Escape" && !busy.current) {event.preventDefault(); cancelled.current = true; setError(undefined); finish(true);}
      }} /> : <button ref={button} type="button" data-testid="workbook-name" aria-label={t("workbook.rename", {name})}
      title={t("workbook.rename", {name})} className="min-w-0 max-w-[360px] truncate rounded px-2 py-1 text-left text-sm font-medium hover:bg-surface-hover"
      onClick={() => {cancelled.current = false; setDraft(name); setError(undefined); setEditing(true);}}>{name}</button>}
    {error ? <span id="workbook-name-error" role="alert" className="w-full text-sm text-danger">{error}</span> : null}
  </header>;
}
