import {useEffect,useRef,useState} from "react";
import {WORKBOOK_PROTECTION_PERMISSIONS,createWorkbookProtectionCommand,getWorkbookProtectionReadModel,getWorkbookCellLockReadModel,
  type WorkbookSession,type WorkbookProtectionChange} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog,type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {RadioGroup} from "./kit/RadioGroup";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";

/** A captured target and local draft; session owns protection and availability. */
export function WorkbookProtectionDialog({session,mode="sheet",onClose,returnFocusToGrid,displayLanguage}:{
  session:WorkbookSession;mode?:"sheet"|"cells";onClose():void;returnFocusToGrid():void;displayLanguage?:DisplayLanguageSetting;
}){
  const {t}=getUiStrings(displayLanguage),dialog=useRef<ModalDialogHandle>(null),cancel=useRef<HTMLButtonElement>(null),source=useRef(session);
  const [snapshot]=useState(session.snapshot),model=getWorkbookProtectionReadModel(snapshot);
  const [permissions,setPermissions]=useState({...model.permissions});
  const [lockState]=useState(()=>mode==="cells"?getWorkbookCellLockReadModel(snapshot):"unavailable");
  const [locked,setLocked]=useState<boolean|undefined>(lockState==="locked"?true:lockState==="unlocked"?false:undefined);
  const submission=useSessionSubmit({toError:()=>t("protection.rejected")}),{busy,error,setError}=submission;
  // The primary action takes focus on open (Cancel when it is unavailable), and again when a commit ends with the dialog
  // still open (while busy the dialog holds it).
  const apply=useRef<HTMLButtonElement>(null);
  const initialFocus={get current():HTMLButtonElement|null{return apply.current&&!apply.current.disabled?apply.current:cancel.current;}};
  useEffect(()=>{if(!busy)initialFocus.current?.focus();},[busy]);
  const execute=async(change:WorkbookProtectionChange)=>{
    if(submission.isBusy())return;
    if(source.current!==session){setError(t("protection.stale"));return;}
    const result=await submission.run(()=>session.execute(createWorkbookProtectionCommand(snapshot,change)));
    if(!result)return;
    if(result.status==="rejected")setError(t(result.code==="staleRevision"||result.code==="selectionChanged"?"protection.stale":result.code==="protectionVerificationRequired"?"protection.verifier":"protection.rejected"));
    else if(result.status==="committed"||result.status==="unchanged")dialog.current?.close();
  };
  const primary=mode==="cells"?"protection.apply":model.protected?"protection.unprotect":"protection.protect";
  const canApply=mode==="cells"?model.canLock&&locked!==undefined:model.protected?model.canUnprotect:model.canProtect;
  // The grid's key, pointer and menu handlers must not see this dialog's events.
  return <div className="contents" onContextMenu={event=>event.stopPropagation()} onPointerDown={event=>event.stopPropagation()}
    onPointerUp={event=>event.stopPropagation()} onKeyDown={event=>event.stopPropagation()}>
    <ModalDialog ref={dialog} testId="protection-dialog" size="lg" busy={busy}
      title={<>{t(mode==="cells"?"protection.cells":model.protected?"protection.status":"protection.protect")} · {model.sheetName}</>}
      initialFocusRef={initialFocus} canClose={()=>!submission.isBusy()} onClose={onClose} onReturnFocus={returnFocusToGrid}
      footer={<>
        <Button ref={cancel} data-protection-initial={canApply?undefined:""} disabled={busy} onClick={()=>dialog.current?.close()}>{t("protection.cancel")}</Button>
        <Button ref={apply} data-protection-initial={canApply?"":undefined} variant="primary" data-testid="protection-apply" disabled={busy||!canApply}
          onClick={()=>void execute(mode==="cells"?{kind:"lockCells",locked:locked!}:model.protected?{kind:"unprotect"}:{kind:"protect",permissions})}>{t(primary)}</Button>
      </>}>
      {mode==="cells"?<>
        <p className="mt-3 text-control" data-testid="protection-lock-state">{t("protection.selection")} {t(`protection.${lockState}`)}</p>
        <p className="mt-2 text-control text-fg-secondary">{t("protection.lockHelp")}</p>
        <RadioGroup className="mt-4" orientation="horizontal" legend={t("protection.cellSetting")} disabled={busy||!model.canLock}
          value={locked===undefined?undefined:locked?"locked":"unlocked"} onChange={value=>setLocked(value==="locked")}
          options={[{value:"locked",label:t("protection.locked")},{value:"unlocked",label:t("protection.unlocked")}]} />
        {model.protected?<p className="mt-3 text-control">{t("protection.unprotectFirst")}</p>:null}
      </>:<>
        <p className="mt-3 text-control" data-testid="protection-status">{t(model.verificationRequired?"protection.verifier":model.protected?"protection.passwordlessProtected":"protection.passwordless")}</p>
        <fieldset disabled={busy||model.protected} className="mt-4 grid grid-cols-2 items-start gap-x-6 gap-y-2">
          <legend className="mb-2 text-control font-medium text-fg-secondary">{t("protection.allow")}</legend>
          {WORKBOOK_PROTECTION_PERMISSIONS.map(key=><Checkbox key={key} label={t(`protection.${key}`)} checked={permissions[key]}
            onChange={event=>setPermissions({...permissions,[key]:event.target.checked})}/>)}
        </fieldset>
        <p className="mt-3 text-caption text-fg-secondary">{t("protection.permissionHelp")}</p>
        {model.protected&&!model.verificationRequired?<p className="mt-3 text-control">{t("protection.unprotectFirst")}</p>:null}
        {model.editableRangeCount>0?<p className="mt-3 text-control" data-testid="protection-ranges">{t("protection.ranges")}</p>:null}
      </>}
      {error?<InlineError className="mt-3">{error}</InlineError>:null}
    </ModalDialog>
  </div>;
}
