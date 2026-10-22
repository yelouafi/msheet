import {useRef, useState, useSyncExternalStore, type RefObject} from "react";
import {DialogPopover} from "./ToolbarPopover";
import {useMountedRef} from "./use-mounted-ref";
import {getWorkbookOutlineReadModel, type WorkbookSession, type WorkbookSessionCommand} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

/**
 * One axis's outline: show a level, or expand or collapse a group. Opened from Data > Group (the workspace) or from the
 * standalone structural controls. Applying closes the popover; a committed command returns focus to the grid.
 */
export function WorkbookOutlinePopover({session, axis, displayLanguage, onOutcome, onError, returnFocusToGrid, open, anchorRef, onClose, testId}: {
  session: WorkbookSession; axis: "row" | "column"; displayLanguage?: DisplayLanguageSetting;
  onOutcome(result: WorkbookInteractionResult): void; onError(error: unknown): void; returnFocusToGrid(): void;
  open: boolean; anchorRef: RefObject<HTMLElement | null>; onClose(): void; testId: string;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), {t} = getUiStrings(displayLanguage);
  const model = getWorkbookOutlineReadModel(snapshot).axes.find(item => item.axis === axis)!;
  const mounted = useMountedRef(), pending = useRef(false), [busy, setBusy] = useState(false);
  const run = async (option: {enabled: boolean; command: WorkbookSessionCommand}) => {
    onClose();
    if (!option.enabled || pending.current) return;
    pending.current = true; setBusy(true);
    try {
      const outcome = await session.execute(option.command);
      if (!mounted.current) return;
      onOutcome(outcome);
      if (outcome.status !== "rejected") returnFocusToGrid();
    } catch (failure) {if (mounted.current) onError(failure);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <DialogPopover header open={open} anchorRef={anchorRef} onClose={onClose} onReturnFocus={returnFocusToGrid} testId={testId}
    dialogLabel={t(axis === "row" ? "outline.rowOutline" : "outline.columnOutline")} className="min-w-48">
    <div>
      <div className="flex gap-1">{model.levels.map(level => <button key={level.level} type="button" disabled={busy || !level.enabled}
        aria-label={t(axis === "row" ? "outline.showRowLevel" : "outline.showColumnLevel", {level: level.level})}
        className="rounded-control border border-border px-2" onClick={() => {void run(level);}}>{level.level}</button>)}</div>
      {model.groups.map(group => <button key={group.id} type="button" disabled={busy || !group.enabled}
        data-testid={`workbook-outline-${axis}-${group.id}`} className="block whitespace-nowrap rounded-control p-1"
        onClick={() => {void run(group);}}>{t(axis === "row" ? group.collapsed ? "outline.expandRows" : "outline.collapseRows"
          : group.collapsed ? "outline.expandColumns" : "outline.collapseColumns", {start: group.startLabel, end: group.endLabel})}</button>)}
    </div>
  </DialogPopover>;
}
