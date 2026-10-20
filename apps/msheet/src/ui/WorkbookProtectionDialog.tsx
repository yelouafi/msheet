import {useCallback,useEffect,useId,useRef,useState} from "react";
import {WORKBOOK_PROTECTION_PERMISSIONS,createWorkbookProtectionCommand,getWorkbookProtectionReadModel,getWorkbookCellLockReadModel,
  type WorkbookSession,type WorkbookProtectionChange} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

/** A captured target and local draft; session owns protection and availability. */
export function WorkbookProtectionDialog({session,mode="sheet",onClose,returnFocusToGrid,displayLanguage}:{
  session:WorkbookSession;mode?:"sheet"|"cells";onClose():void;returnFocusToGrid():void;displayLanguage?:DisplayLanguageSetting;
}){
  const {t}=getUiStrings(displayLanguage),title=useId(),root=useRef<HTMLDivElement>(null),pending=useRef(false),source=useRef(session);
  const [snapshot]=useState(session.snapshot),model=getWorkbookProtectionReadModel(snapshot);
  const [permissions,setPermissions]=useState({...model.permissions});
  const [lockState]=useState(()=>mode==="cells"?getWorkbookCellLockReadModel(snapshot):"unavailable");
  const [locked,setLocked]=useState<boolean|undefined>(lockState==="locked"?true:lockState==="unlocked"?false:undefined);
  const [busy,setBusy]=useState(false),[error,setError]=useState<string>();
  const close=useCallback(()=>{if(pending.current)return;onClose();requestAnimationFrame(returnFocusToGrid);},[onClose,returnFocusToGrid]);
  useEffect(()=>{(busy?root.current:root.current?.querySelector<HTMLElement>('[data-protection-initial]'))?.focus();},[busy]);
  const execute=async(change:WorkbookProtectionChange)=>{
    if(pending.current)return;
    if(source.current!==session){setError(t("protection.stale"));return;}
    pending.current=true;setBusy(true);setError(undefined);
    try{
      const result=await session.execute(createWorkbookProtectionCommand(snapshot,change));
      if(result.status==="rejected")setError(t(result.code==="staleRevision"||result.code==="selectionChanged"?"protection.stale":result.code==="protectionVerificationRequired"?"protection.verifier":"protection.rejected"));
      else if(result.status==="committed"||result.status==="unchanged"){onClose();requestAnimationFrame(returnFocusToGrid);}
    }catch{setError(t("protection.rejected"));}
    finally{pending.current=false;setBusy(false);}
  };
  const primary=mode==="cells"?"protection.apply":model.protected?"protection.unprotect":"protection.protect";
  const canApply=mode==="cells"?model.canLock&&locked!==undefined:model.protected?model.canUnprotect:model.canProtect;
  return <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/25 p-4" onContextMenu={event=>event.stopPropagation()}
    onPointerDown={event=>event.stopPropagation()} onPointerUp={event=>event.stopPropagation()} onMouseDown={event=>{if(event.target===event.currentTarget)close();}}>
    <div ref={root} role="dialog" aria-modal="true" aria-labelledby={title} aria-busy={busy} tabIndex={-1} data-testid="protection-dialog"
      className="max-h-[calc(100dvh-32px)] w-full max-w-[520px] overflow-y-auto rounded-2xl border border-gray-200 bg-white p-5 shadow-xl"
      onKeyDown={event=>{
        event.stopPropagation();
        if(event.key==="Escape"){event.preventDefault();close();}
        if(event.key!=="Tab")return;
        if(busy){event.preventDefault();root.current?.focus();return;}
        const candidates=Array.from(root.current!.querySelectorAll<HTMLElement>(':is(button,input):not(:disabled)'));
        // A radio group has one native tab stop, its checked (or first) radio.
        const radios=candidates.filter((e):e is HTMLInputElement=>e instanceof HTMLInputElement&&e.type==="radio");
        const radioStop=radios.find(e=>e.checked)??radios[0];
        const controls=candidates.filter(e=>!radios.includes(e as HTMLInputElement)||e===radioStop);
        const first=controls[0],last=controls.at(-1);
        if(!first){event.preventDefault();root.current?.focus();}
        else if(document.activeElement===root.current){event.preventDefault();(event.shiftKey?last:first)?.focus();}
        // Reverse entry to an unchecked group may land on its last radio.
        else if(event.shiftKey&&(document.activeElement===first||first===radioStop&&radios.includes(document.activeElement as HTMLInputElement))){event.preventDefault();last?.focus();}
        else if(!event.shiftKey&&document.activeElement===last){event.preventDefault();first.focus();}
      }}>
      <h2 id={title} className="text-lg font-semibold">{t(mode==="cells"?"protection.cells":model.protected?"protection.status":"protection.protect")} · {model.sheetName}</h2>
      {mode==="cells"?<>
        <p className="mt-3 text-sm" data-testid="protection-lock-state">{t("protection.selection")} {t(`protection.${lockState}`)}</p>
        <p className="mt-2 text-sm text-gray-600">{t("protection.lockHelp")}</p>
        <fieldset disabled={busy||!model.canLock} className="mt-4 flex flex-wrap gap-5">
          <legend className="mb-2 text-sm font-medium">{t("protection.cellSetting")}</legend>
          {([true,false]as const).map(value=><label key={String(value)} className="flex items-center gap-2 text-sm"><input type="radio" name={title} checked={locked===value}
            onChange={()=>setLocked(value)}/>{t(value?"protection.locked":"protection.unlocked")}</label>)}
        </fieldset>
        {model.protected?<p className="mt-3 text-sm">{t("protection.unprotectFirst")}</p>:null}
      </>:<>
        <p className="mt-3 text-sm" data-testid="protection-status">{t(model.verificationRequired?"protection.verifier":model.protected?"protection.passwordlessProtected":"protection.passwordless")}</p>
        <fieldset disabled={busy||model.protected} className="mt-4 grid gap-2 sm:grid-cols-2">
          <legend className="mb-2 text-sm font-medium">{t("protection.allow")}</legend>
          {WORKBOOK_PROTECTION_PERMISSIONS.map(key=><label key={key} className="flex items-center gap-2 text-sm"><input type="checkbox" checked={permissions[key]}
            onChange={event=>setPermissions({...permissions,[key]:event.target.checked})}/>{t(`protection.${key}`)}</label>)}
        </fieldset>
        <p className="mt-3 text-xs text-gray-600">{t("protection.permissionHelp")}</p>
        <p className="mt-2 text-xs text-gray-600">{t("protection.unsupported")}</p>
        {model.protected&&!model.verificationRequired?<p className="mt-3 text-sm">{t("protection.unprotectFirst")}</p>:null}
        {model.editableRangeCount>0?<p className="mt-3 text-sm" data-testid="protection-ranges">{t("protection.ranges")}</p>:null}
      </>}
      {error?<p role="alert" className="mt-3 text-sm text-red-700">{error}</p>:null}
      <div className="mt-5 flex flex-wrap justify-end gap-2">
        <button type="button" data-protection-initial disabled={busy} onClick={close} className="rounded bg-gray-100 px-4 py-2 text-sm">{t("protection.cancel")}</button>
        <button type="button" data-testid="protection-apply" disabled={busy||!canApply} className="rounded bg-green-700 px-4 py-2 text-sm text-white disabled:bg-gray-300"
          onClick={()=>void execute(mode==="cells"?{kind:"lockCells",locked:locked!}:model.protected?{kind:"unprotect"}:{kind:"protect",permissions})}>{t(primary)}</button>
      </div>
    </div>
  </div>;
}
