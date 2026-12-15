import {useEffect,useMemo,useRef,useState} from "react";
import {getWorkbookNoteReadModel,type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog,type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {TextInput} from "./kit/inputs";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";

/** Browser-owned draft over a captured semantic target; no mutation until Save. */
export function WorkbookNoteDialog({session,mode:initialMode="view",onClose,returnFocusToGrid,displayLanguage}: {
  session:WorkbookSession;mode?:"view"|"edit";onClose():void;returnFocusToGrid():void;displayLanguage?:DisplayLanguageSetting;
}) {
  const {t}=getUiStrings(displayLanguage), dialog=useRef<ModalDialogHandle>(null);
  const source=useRef(session);
  const [snapshot]=useState(session.snapshot), [mode,setMode]=useState(initialMode);
  const initial=getWorkbookNoteReadModel(snapshot);
  const [draft,setDraft]=useState(initial.draft);
  const submission=useSessionSubmit({toError:()=>t("note.rejected")}),{busy,error,setError}=submission;
  const model=getWorkbookNoteReadModel(snapshot,draft);
  // Edit mode starts in the text; view mode on Close. Switching to edit moves focus to the text.
  const text=useRef<HTMLTextAreaElement>(null), closeButton=useRef<HTMLButtonElement>(null);
  const initialFocus=useMemo(()=>({get current():HTMLElement|null{return mode==="edit"?text.current:closeButton.current;}}),[mode]);
  useEffect(()=>{initialFocus.current?.focus();},[initialFocus]);
  const execute=async(remove=false)=>{
    if(source.current!==session){setError(t("note.stale"));return;}
    const command=remove?model.removeCommand:model.command;if(!command)return;
    const result=await submission.run(()=>session.execute(command));
    if(!result)return;
    if(result.status==="rejected")setError(t(result.code==="staleRevision"||result.code==="notActiveCell"?"note.stale":"note.rejected"));
    else if(result.status==="committed"||result.status==="unchanged")dialog.current?.close();
  };
  // The grid hosts this dialog in its own subtree: grid pointer, menu and key handlers must not see its events.
  return <div className="contents" onContextMenu={event=>event.stopPropagation()} onPointerDown={event=>event.stopPropagation()}
    onPointerUp={event=>event.stopPropagation()} onKeyDown={event=>event.stopPropagation()}>
    <ModalDialog ref={dialog} testId="note-dialog" size="lg" busy={busy} dismissOnBackdrop={mode==="view"}
      title={<>{t(mode==="view"?"note.view":initial.note?"note.edit":"note.add")} · {model.target.label}</>}
      initialFocusRef={initialFocus} canClose={()=>!submission.isBusy()} onClose={onClose} onReturnFocus={returnFocusToGrid}
      footer={<>
        {model.removeCommand?<Button variant="danger-subtle" className="mr-auto" disabled={busy} onClick={()=>void execute(true)}>{t("note.delete")}</Button>:null}
        <Button ref={closeButton} disabled={busy} onClick={()=>dialog.current?.close()}>{t(mode==="view"?"note.close":"note.cancel")}</Button>
        {mode==="view"?model.editEnabled?<Button variant="primary" onClick={()=>setMode("edit")}>{t("note.edit")}</Button>:null
          :<Button variant="primary" data-testid="note-save" disabled={busy||!model.command} onClick={()=>void execute()}>{t("note.save")}</Button>}
      </>}>
      <div className="mt-3 flex flex-col gap-3">
        <Field label={t("note.author")}>
          <TextInput aria-label={t("note.author")} data-testid="note-author" readOnly={!!initial.note||mode==="view"} value={draft.author} disabled={busy}
            onChange={event=>{setDraft({...draft,author:event.target.value});setError(undefined);}} />
        </Field>
        {mode==="view"?<div data-testid="note-text" tabIndex={0} aria-label={t("note.text")} className="max-h-64 overflow-auto whitespace-pre-wrap break-words rounded-control bg-surface-muted p-3 text-control">{initial.note?.text || t("note.empty")}</div>
          :<Field label={t("note.text")}><textarea ref={text} aria-label={t("note.text")} data-testid="note-input" rows={6}
            className="w-full resize-y rounded-control border border-border-strong bg-surface p-2 text-control text-fg outline-none focus:border-accent focus:ring-2 focus:ring-focus/20 disabled:bg-surface-muted"
            value={draft.text} disabled={busy} onChange={event=>{setDraft({...draft,text:event.target.value});setError(undefined);}} /></Field>}
        {model.reason?<p className="text-control" data-testid="note-unavailable">{t(model.reason==="threaded"?"note.threaded":model.reason==="protected"?"note.protected":"note.unavailable")}</p>:null}
        {mode==="edit"&&model.invalidAuthor?<p className="text-control">{t("note.authorRequired")}</p>:null}
        {error?<InlineError>{error}</InlineError>:null}
      </div>
    </ModalDialog>
  </div>;
}
