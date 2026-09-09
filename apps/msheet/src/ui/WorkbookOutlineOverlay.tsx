import {useEffect, useRef, useState} from "react";
import type {WorkbookOutlineOverlayViewModel} from "./spreadsheet-ui-renderer";
import type {WorkbookOutlineCommand} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookOutlineOverlay({model, displayLanguage, dispatchCommand, onError, returnFocusToGrid}: {
  model: WorkbookOutlineOverlayViewModel; displayLanguage?: DisplayLanguageSetting;
  dispatchCommand(command: WorkbookOutlineCommand): Promise<WorkbookInteractionResult>;
  onError(error: unknown): void; returnFocusToGrid(): void;
}) {
  const {t} = getUiStrings(displayLanguage), mounted = useRef(true), pending = useRef(false);
  const [busy, setBusy] = useState(false);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const run = async (control: {enabled: boolean; command: WorkbookOutlineCommand}) => {
    if (!control.enabled || pending.current) return;
    pending.current = true; setBusy(true);
    try {await dispatchCommand(control.command); if (mounted.current) returnFocusToGrid();}
    catch (error) {if (mounted.current) onError(error);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  const buttonClass = "absolute flex items-center justify-center rounded-[2px] border border-slate-400 bg-slate-50 text-[10px] leading-none text-slate-700 focus:ring-2 focus:ring-blue-500 disabled:opacity-40";
  if (!model.brackets.length && !model.controls.length && !model.levelControls.length) return null;
  return <div data-testid="workbook-outline-gutter" style={{position: "absolute", inset: 0, pointerEvents: "none", overflow: "hidden", zIndex: 5}}>
    {model.brackets.flatMap(bracket => bracket.segments.map((rect, index) => <div key={`${bracket.id}:${index}`}
      aria-hidden="true" style={{position: "absolute", ...rect, background: "#94a3b8"}} />))}
    {model.levelControls.map(control => <button key={control.id} type="button" data-testid={`workbook-outline-level-${control.axis}-${control.level}`}
      aria-label={t(control.axis === "row" ? "outline.showRowLevel" : "outline.showColumnLevel", {level: control.level})}
      aria-pressed={control.selected} disabled={busy || !control.enabled} className={buttonClass}
      style={{...control.rect, pointerEvents: "auto", background: control.selected ? "#dbeafe" : undefined}}
      onPointerDown={event => event.stopPropagation()} onClick={event => {event.stopPropagation(); void run(control);}}>{control.level}</button>)}
    {model.controls.map(control => <button key={control.id} type="button" data-testid={`workbook-outline-control-${control.axis}-${control.groupId}`}
      aria-label={t(control.axis === "row" ? control.collapsed ? "outline.expandRows" : "outline.collapseRows"
        : control.collapsed ? "outline.expandColumns" : "outline.collapseColumns", {start: control.startLabel, end: control.endLabel})}
      aria-expanded={!control.collapsed} disabled={busy || !control.enabled} className={buttonClass}
      style={{...control.rect, pointerEvents: "auto"}} onPointerDown={event => event.stopPropagation()}
      onClick={event => {event.stopPropagation(); void run(control);}}>{control.collapsed ? "+" : "−"}</button>)}
  </div>;
}
