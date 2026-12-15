import {OutlineToggleIcon} from "./icons";
import {useMountedRef} from "./use-mounted-ref";
import {useRef, useState} from "react";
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
  const {t} = getUiStrings(displayLanguage), mounted = useMountedRef(), pending = useRef(false);
  const [busy, setBusy] = useState(false);
  const run = async (control: {enabled: boolean; command: WorkbookOutlineCommand}) => {
    if (!control.enabled || pending.current) return;
    pending.current = true; setBusy(true);
    try {await dispatchCommand(control.command); if (mounted.current) returnFocusToGrid();}
    catch (error) {if (mounted.current) onError(error);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  const buttonClass = "absolute flex items-center justify-center rounded-xs border border-fg-muted bg-surface-muted text-caption leading-none text-fg-secondary focus:ring-2 focus:ring-focus disabled:opacity-40";
  if (!model.brackets.length && !model.controls.length && !model.levelControls.length) return null;
  return <div data-testid="workbook-outline-gutter" style={{position: "absolute", inset: 0, pointerEvents: "none", overflow: "hidden", zIndex: 5}}>
    {model.brackets.flatMap(bracket => bracket.segments.map((rect, index) => <div key={`${bracket.id}:${index}`}
      aria-hidden="true" style={{position: "absolute", ...rect, background: "var(--color-fg-muted)"}} />))}
    {model.levelControls.map(control => <button key={control.id} type="button" data-testid={`workbook-outline-level-${control.axis}-${control.level}`}
      aria-label={t(control.axis === "row" ? "outline.showRowLevel" : "outline.showColumnLevel", {level: control.level})}
      aria-pressed={control.selected} disabled={busy || !control.enabled} className={buttonClass}
      style={{...control.rect, pointerEvents: "auto", background: control.selected ? "var(--color-accent-subtle)" : undefined}}
      onPointerDown={event => event.stopPropagation()} onClick={event => {event.stopPropagation(); void run(control);}}>{control.level}</button>)}
    {model.controls.map(control => <button key={control.id} type="button" data-testid={`workbook-outline-control-${control.axis}-${control.groupId}`}
      aria-label={t(control.axis === "row" ? control.collapsed ? "outline.expandRows" : "outline.collapseRows"
        : control.collapsed ? "outline.expandColumns" : "outline.collapseColumns", {start: control.startLabel, end: control.endLabel})}
      title={t(control.axis === "row" ? control.collapsed ? "outline.expandRows" : "outline.collapseRows"
        : control.collapsed ? "outline.expandColumns" : "outline.collapseColumns", {start: control.startLabel, end: control.endLabel})}
      aria-expanded={!control.collapsed} disabled={busy || !control.enabled} className={buttonClass}
      style={{...control.rect, pointerEvents: "auto"}} onPointerDown={event => event.stopPropagation()}
      onClick={event => {event.stopPropagation(); void run(control);}}><OutlineToggleIcon expand={control.collapsed} /></button>)}
  </div>;
}
