import {useRef, useState} from "react";
import {useMountedRef} from "./use-mounted-ref";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import type {WorkbookPivotMemberOverlayViewModel} from "./spreadsheet-ui-renderer";
import type {WorkbookPivotEditorCommand} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
export function WorkbookPivotMemberOverlay({models, displayLanguage, dispatchCommand, onError, returnFocusToGrid}: {
  models: readonly WorkbookPivotMemberOverlayViewModel[]; displayLanguage?: DisplayLanguageSetting;
  dispatchCommand(command: WorkbookPivotEditorCommand): Promise<WorkbookInteractionResult>;
  onError(error: unknown): void; returnFocusToGrid(): void;
}) {
  const {t} = getUiStrings(displayLanguage), mounted = useMountedRef(), pending = useRef(false), [busy, setBusy] = useState(false);
  const run = async (model: WorkbookPivotMemberOverlayViewModel["readModel"]) => {
    if (!model.enabled || pending.current) return;
    pending.current = true; setBusy(true);
    try {const outcome = await dispatchCommand(model.command); if (outcome?.status === "rejected") throw Error(outcome.message); if (mounted.current) returnFocusToGrid();}
    catch (error) {if (mounted.current) onError(error);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <>{models.map(({id, paneRect, buttonRect, readModel: model}) => {
    const label = t(model.expanded ? "pivotTable.collapseMember" : "pivotTable.expandMember", {label: model.label});
    return <div key={id} style={{position: "absolute", ...paneRect, overflow: "hidden", pointerEvents: "none", zIndex: 1}}>
      <button type="button" aria-label={label} title={label} aria-expanded={model.expanded} disabled={busy || !model.enabled}
        data-testid={`pivot-table-member-expansion-${model.row}-${model.col}`} data-member-axis={model.axis} data-member-id={model.memberId}
        className="absolute flex items-center justify-center rounded-none border border-border-strong bg-surface-muted p-0 shadow-none hover:border-fg-muted hover:bg-surface-hover focus:outline-none focus:ring-1 focus:ring-focus/60 disabled:opacity-40"
        style={{...buttonRect, pointerEvents: "auto"}} onPointerDown={event => {event.preventDefault(); event.stopPropagation();}}
        onClick={event => {event.stopPropagation(); void run(model);}}>
        <span aria-hidden="true" className="relative block h-[10px] w-[10px]" data-testid="pivot-table-member-expansion-icon">
          <span className="absolute left-0 top-1/2 h-px w-full -translate-y-1/2 bg-fg-secondary" />
          {!model.expanded ? <span className="absolute left-1/2 top-0 h-full w-px -translate-x-1/2 bg-fg-secondary" /> : null}
        </span>
      </button>
    </div>;
  })}</>;
}
