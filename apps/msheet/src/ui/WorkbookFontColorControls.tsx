import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookToolbarFormattingReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

type Field = "fontFamily" | "fontSize" | "textColor" | "bgColor";
function FieldForm({label, value, disabled, applyLabel, onSubmit}: {
  label: string; value: string; disabled: boolean; applyLabel: string; onSubmit: (value: string) => void;
}) {
  const [draft, setDraft] = useState(value);
  useEffect(() => {setDraft(value);}, [value]);
  return <form className="grid grid-cols-[minmax(0,1fr)_auto] items-end gap-2" onSubmit={event => {event.preventDefault(); if (!disabled) onSubmit(draft);}}>
    <label className="text-sm">{label}<input aria-label={label} disabled={disabled} value={draft}
      className="mt-1 w-full rounded border border-gray-300 p-1" onChange={event => setDraft(event.target.value)} /></label>
    <button type="submit" aria-label={`${applyLabel}: ${label}`} disabled={disabled} className="rounded border border-gray-200 px-2 py-1 text-sm hover:bg-gray-100 disabled:opacity-40">{applyLabel}</button>
  </form>;
}

export function WorkbookFontColorControls({session, displayLanguage, onOutcome, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarFormattingReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const root = useRef<HTMLDetailsElement>(null), pending = useRef(false), mounted = useRef(true);
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>(), [left, setLeft] = useState(0);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const measure = () => {
    if (!root.current?.open) return;
    const rect = root.current.getBoundingClientRect(), width = Math.min(256, window.innerWidth * .85);
    setLeft(Math.max(-rect.left, Math.min(0, window.innerWidth - rect.left - width - 8)));
  };
  useEffect(() => {window.addEventListener("resize", measure); return () => window.removeEventListener("resize", measure);}, []);
  const submit = async (field: Field, value: string) => {
    if (pending.current || !model.enabled) return;
    pending.current = true; setBusy(true); setError(undefined);
    try {
      const result = await session.formatSelection({[field]: value === "" ? null : field === "fontSize" ? Number(value) : value});
      if (mounted.current) {onOutcome(result); if (result.status === "rejected") setError(result.message);}
    } catch (error) {if (mounted.current) {setError(String(error)); onError(error);}}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  const fields = [
    {field: "fontFamily", label: t("toolbar.fontFamily.label"), value: model.currentFontFamily ?? ""},
    {field: "fontSize", label: t("toolbar.fontSize.label"), value: String(model.currentFontSize)},
    {field: "textColor", label: t("toolbar.textColor"), value: model.activeCellFormat?.textColor ?? ""},
    {field: "bgColor", label: t("toolbar.backgroundColor"), value: model.activeCellFormat?.bgColor ?? ""},
  ] as const;
  return <details data-testid="workbook-font-color-controls" ref={root} className="relative" onToggle={measure} onKeyDown={event => {if (event.key === "Escape") {
    event.preventDefault(); if (root.current) {root.current.open = false; root.current.querySelector("summary")?.focus();}
  }}}>
    <summary className="cursor-pointer rounded px-2 py-1 text-sm hover:bg-gray-100">{t("toolbar.group.textStyle")}</summary>
    <div style={{left}} className="absolute top-full z-50 mt-1 flex max-h-[65vh] w-64 max-w-[85vw] flex-col gap-3 overflow-auto rounded border border-gray-200 bg-white p-3 shadow-lg">
      {fields.map(field => <FieldForm key={`${snapshot.activeSheetId}:${model.activeCellLabel}:${field.field}`} label={field.label} value={field.value}
        disabled={!model.enabled || busy} applyLabel={t("sheet.tabColorApply")} onSubmit={value => {void submit(field.field, value);}} />)}
      {error ? <p role="alert" className="text-sm text-red-700">{error}</p> : null}
    </div>
  </details>;
}
