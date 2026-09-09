import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookToolbarBordersReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookBorderStyleControls({session, displayLanguage, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarBordersReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const [color, setColor] = useState(model.style.color), [invalid, setInvalid] = useState(false);
  const [left, setLeft] = useState(0);
  const root = useRef<HTMLDetailsElement>(null);
  useEffect(() => {setColor(model.style.color); setInvalid(false);}, [model.style.color]);
  const measure = () => {
    if (!root.current?.open) return;
    const rect = root.current.getBoundingClientRect(), width = Math.min(240, window.innerWidth * .85);
    setLeft(Math.max(-rect.left, Math.min(0, window.innerWidth - rect.left - width - 8)));
  };
  useEffect(() => {window.addEventListener("resize", measure); return () => window.removeEventListener("resize", measure);}, []);
  return <details data-testid="workbook-border-style-controls" ref={root} onToggle={measure} className="relative" onKeyDown={event => {if (event.key === "Escape") {
    event.preventDefault(); if (root.current) {root.current.open = false; root.current.querySelector("summary")?.focus();}
  }}}>
    <summary className="cursor-pointer rounded px-2 py-1 text-sm hover:bg-gray-100">{t("toolbar.borders.options")}</summary>
    <fieldset disabled={!model.enabled} style={{left}} className="absolute left-0 top-full z-50 mt-1 flex w-60 max-w-[85vw] flex-col gap-2 rounded border border-gray-200 bg-white p-3 shadow-lg">
      <label className="text-sm">{t("toolbar.borders.thickness")}
        <select aria-label={t("toolbar.borders.thickness")} className="mt-1 w-full rounded border border-gray-300 p-1" value={model.strokes.find(stroke => stroke.active)?.id ?? ""}
          onChange={event => {const stroke = model.strokes.find(stroke => stroke.id === event.target.value); if (stroke?.enabled) {
            try {session.setBorderStyle(stroke.style);} catch (error) {onError(error);}
          }}}>
          <option value="" disabled>{t("toolbar.borders.thicknessOptions")}</option>
          {model.strokes.map(stroke => <option key={stroke.id} value={stroke.id}>{t(`toolbar.borderStroke.${stroke.id}`)}</option>)}
        </select>
      </label>
      <form className="flex flex-col gap-2" onSubmit={event => {
        event.preventDefault();
        if (!model.enabled) return;
        try {session.setBorderStyle({color}); setColor(session.snapshot().borderStyle.color); setInvalid(false);}
        catch {setInvalid(true);}
      }}>
        <label className="text-sm">{t("toolbar.borders.color")}<input aria-label={t("toolbar.borders.color")} aria-invalid={invalid || undefined}
          className="mt-1 w-full rounded border border-gray-300 p-1" value={color} onChange={event => {setColor(event.target.value); setInvalid(false);}} /></label>
        <button type="submit" className="rounded border border-gray-200 px-2 py-1 text-sm hover:bg-gray-100">{t("sheet.tabColorApply")}</button>
      </form>
    </fieldset>
  </details>;
}
