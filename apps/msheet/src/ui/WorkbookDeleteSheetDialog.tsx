import {useEffect, useRef, useState} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useModalFocus} from "./use-modal-focus";

/** Confirmation captures its target, independent of later active-sheet changes. */
export function WorkbookDeleteSheetDialog({session, target, displayLanguage, onClose, onOutcome, onError}: {
  session: WorkbookSession; target: {sheetId: string; name: string}; displayLanguage?: DisplayLanguageSetting;
  onClose: () => void; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const {t} = getUiStrings(displayLanguage), root = useRef<HTMLDivElement>(null), cancel = useRef<HTMLButtonElement>(null);
  const pending = useRef(false), closed = useRef(false), mounted = useRef(true);
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const close = () => {if (!closed.current) {closed.current = true; onClose();}};
  const {closeAndRestoreFocus} = useModalFocus({containerRef: root, initialFocusRef: cancel, onClose: close});
  const submit = async () => {
    if (pending.current || closed.current) return;
    pending.current = true; setBusy(true);
    try {
      const result = await session.execute({kind: "sheet.delete", sheetId: target.sheetId});
      if (!mounted.current || closed.current) return;
      onOutcome(result);
      if (result.status === "rejected") setError(result.message);
      else closeAndRestoreFocus();
    } catch (error) {if (mounted.current && !closed.current) {setError(String(error)); onError(error);}}
    finally {pending.current = false; if (mounted.current && !closed.current) setBusy(false);}
  };
  return <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4">
    <div ref={root} role="dialog" aria-modal="true" aria-label={t("sheet.deleteTitle")} className="w-full max-w-sm rounded-xl border border-gray-200 bg-white p-5 shadow-xl">
      <h2 className="text-lg font-semibold">{t("sheet.deleteTitle")}</h2>
      <p className="my-3 text-sm">{t("sheet.deleteConfirm", {name: target.name})}</p>
      {error ? <p role="alert" className="my-2 text-sm text-red-700">{error}</p> : null}
      <div className="flex justify-end gap-2">
        <button ref={cancel} type="button" className="rounded bg-gray-100 px-3 py-2" onClick={closeAndRestoreFocus}>{t("sheet.cancel")}</button>
        <button type="button" className="rounded bg-red-600 px-3 py-2 text-white disabled:opacity-40" disabled={busy}
          onClick={() => {void submit();}}>{t("sheet.delete")}</button>
      </div>
    </div>
  </div>;
}
