import {useCallback,useEffect,useId,useRef,useState} from "react";
import {getWorkbookNoteReadModel,type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

/** Browser-owned draft over a captured semantic target; no mutation until Save. */
export function WorkbookNoteDialog({session,mode:initialMode="view",onClose,returnFocusToGrid,displayLanguage}: {
  session:WorkbookSession;mode?:"view"|"edit";onClose():void;returnFocusToGrid():void;displayLanguage?:DisplayLanguageSetting;
}) {
  const {t}=getUiStrings(displayLanguage), title=useId(), root=useRef<HTMLDivElement>(null), pending=useRef(false);
  const source=useRef(session);
  const [snapshot]=useState(session.snapshot), [mode,setMode]=useState(initialMode);
  const initial=getWorkbookNoteReadModel(snapshot);
  const [draft,setDraft]=useState(initial.draft), [error,setError]=useState<string>(),[busy,setBusy]=useState(false);
  const model=getWorkbookNoteReadModel(snapshot,draft);
  const close=useCallback(()=>{if(pending.current)return;onClose();requestAnimationFrame(returnFocusToGrid);},[onClose,returnFocusToGrid]);
  useEffect(()=>{if(busy)root.current?.focus();},[busy]);
  useEffect(()=>{root.current?.querySelector<HTMLElement>(mode==="edit"?'textarea':'[data-note-close]')?.focus();},[mode]);
  const execute=async(remove=false)=>{
    if(source.current!==session){setError(t("note.stale"));return;}
    const command=remove?model.removeCommand:model.command;if(!command||pending.current)return;
    pending.current=true;setBusy(true);setError(undefined);
    try {
      const result=await session.execute(command);
      if(result.status==="rejected"){setError(t(result.code==="staleRevision"||result.code==="notActiveCell"?"note.stale":"note.rejected"));}
      else if(result.status==="committed"||result.status==="unchanged"){onClose();requestAnimationFrame(returnFocusToGrid);}
    } catch {setError(t("note.rejected"));}
    finally{pending.current=false;setBusy(false);}
  };
  return <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/25 p-4" onContextMenu={event=>event.stopPropagation()} onPointerDown={event=>event.stopPropagation()} onPointerUp={event=>event.stopPropagation()} onMouseDown={event=>{if(event.target===event.currentTarget)close();}}>
    <div ref={root} tabIndex={-1} aria-busy={busy} role="dialog" aria-modal="true" aria-labelledby={title} data-testid="note-dialog"
      className="max-h-[calc(100dvh-32px)] w-full max-w-[460px] overflow-y-auto rounded-2xl border border-gray-200 bg-white p-5 shadow-xl"
      onKeyDown={event=>{
        event.stopPropagation();
        if(event.key==="Escape"){event.preventDefault();event.stopPropagation();close();}
        if(event.key!=="Tab")return;
        if(busy){event.preventDefault();root.current?.focus();return;}
        const controls=Array.from(root.current!.querySelectorAll<HTMLElement>(':is(button,input,textarea,[tabindex="0"]):not(:disabled)'));
        if(!controls.length){event.preventDefault();root.current?.focus();return;}
        const first=controls[0],last=controls.at(-1);
        if(document.activeElement===root.current){event.preventDefault();(event.shiftKey?last:first)?.focus();return;}
        if(event.shiftKey&&document.activeElement===first){event.preventDefault();last?.focus();}
        else if(!event.shiftKey&&document.activeElement===last){event.preventDefault();first?.focus();}
        event.stopPropagation();
      }}>
      <h2 id={title} className="text-lg font-semibold">{t(mode==="view"?"note.view":initial.note?"note.edit":"note.add")} · {model.target.label}</h2>
      <label className="mt-3 block text-sm">{t("note.author")}
        <input aria-label={t("note.author")} data-testid="note-author" className={`mt-1 w-full rounded border border-gray-300 p-2 ${initial.note||mode === "view" ? "bg-gray-50 text-gray-600" : ""}`}
          readOnly={!!initial.note||mode==="view"} value={draft.author} disabled={busy}
          onChange={event=>{setDraft({...draft,author:event.target.value});setError(undefined);}} />
      </label>
      {mode==="view"?<div data-testid="note-text" tabIndex={0} aria-label={t("note.text")} className="mt-3 max-h-64 overflow-auto whitespace-pre-wrap break-words rounded bg-gray-50 p-3 text-sm">{initial.note?.text || t("note.empty")}</div>
        :<label className="mt-3 block text-sm">{t("note.text")}<textarea aria-label={t("note.text")} data-testid="note-input" rows={6}
          className="mt-1 w-full resize-y rounded border border-gray-300 p-2 text-sm" value={draft.text} disabled={busy}
          onChange={event=>{setDraft({...draft,text:event.target.value});setError(undefined);}} /></label>}
      {model.reason?<p className="mt-2 text-sm" data-testid="note-unavailable">{t(model.reason==="threaded"?"note.threaded":model.reason==="protected"?"note.protected":"note.unavailable")}</p>:null}
      {mode==="edit"&&model.invalidAuthor?<p className="mt-2 text-sm">{t("note.authorRequired")}</p>:null}
      {error?<p role="alert" className="mt-2 text-sm text-red-700">{error}</p>:null}
      <div className="mt-4 flex flex-wrap justify-between gap-2">
        {model.removeCommand?<button type="button" disabled={busy} onClick={()=>void execute(true)} className="rounded px-3 py-2 text-sm text-red-700">{t("note.delete")}</button>:<span/>}
        <div className="flex flex-wrap gap-2">
          <button type="button" data-note-close disabled={busy} onClick={close} className="rounded bg-gray-100 px-4 py-2 text-sm">{t(mode==="view"?"note.close":"note.cancel")}</button>
          {mode==="view"?model.editEnabled?<button type="button" onClick={()=>setMode("edit")} className="rounded bg-green-700 px-4 py-2 text-sm text-white">{t("note.edit")}</button>:null
            :<button type="button" data-testid="note-save" disabled={busy||!model.command} onClick={()=>void execute()} className="rounded bg-green-700 px-4 py-2 text-sm text-white disabled:bg-gray-300">{t("note.save")}</button>}
        </div>
      </div>
    </div>
  </div>;
}
