import {ClearFilterIcon} from "./icons";
import {resolveWorkbookSlicerDrag} from "./spreadsheet-ui-renderer";
import type {ComponentProps} from "react";
import {SheetObjectFrame} from "./controls/SheetObjectFrame";
import type {WorkbookSlicerOverlayViewModel} from "./spreadsheet-ui-renderer";
import type {WorkbookSlicerSelectionCommand, WorkbookSlicerEditorCommand, WorkbookTimelineRangeCommand} from "./spreadsheet-ui-session";
import {resolveDisplayLanguage, type DisplayLanguageSetting} from "./display-language";
import {getUiMessage} from "./ui-messages";

export function WorkbookSlicerOverlay({model, ...props}: {
  frame: Parameters<typeof resolveWorkbookSlicerDrag>[0];
  applyAnchor(command: NonNullable<ReturnType<typeof resolveWorkbookSlicerDrag>>["command"]): Promise<void>;
  model: WorkbookSlicerOverlayViewModel;
  displayLanguage?: DisplayLanguageSetting;
  dispatchCommand(command: WorkbookSlicerSelectionCommand | WorkbookSlicerEditorCommand | WorkbookTimelineRangeCommand): void;
  selectObject(objectId: string | null): void;
  returnFocusToGrid(): void;
}) {
  return <div style={{...model.clipRect, position: "absolute", overflow: "hidden", pointerEvents: "none"}}>
    {model.readError ? <p role="alert">{model.readError}</p> : null}
    {model.objects.map(object => <SlicerObject key={object.id} object={object} {...props} />)}
  </div>;
}
function SlicerObject({object, frame, applyAnchor, displayLanguage, dispatchCommand, selectObject, returnFocusToGrid}:
  Omit<ComponentProps<typeof WorkbookSlicerOverlay>, "model"> & {object: WorkbookSlicerOverlayViewModel["objects"][number]}) {
  const language = resolveDisplayLanguage({displayLanguage});
  return <SheetObjectFrame object={object} frame={frame} gestureKey={frame.slicers.gestureKey} testId="workbook-slicer"
      resolveDrag={resolveWorkbookSlicerDrag} applyAnchor={applyAnchor} editable={!!object.anchorTarget} moveFrom="handle" focusOnSelect={false}
      className="flex flex-col overflow-hidden rounded border bg-surface shadow-sm" idleBorderClassName="border-border-strong"
      ariaBusy={object.readModel?.isBusy ?? false} selectObject={selectObject} returnFocusToGrid={returnFocusToGrid}
      onKeyDown={event => {if (event.target === event.currentTarget && (event.key === "Delete" || event.key === "Backspace") && object.deleteCommand) {event.preventDefault(); dispatchCommand(object.deleteCommand); returnFocusToGrid();}}}>
      {({beginMove}) => <>
      <div data-testid={`workbook-slicer-drag-${object.id}`} onPointerDown={beginMove} className="flex cursor-move items-center justify-between gap-2 border-b bg-surface-muted px-3 py-2">
        <strong className="truncate text-xs">{object.readModel?.fieldName ?? object.name}</strong>
        <button type="button" className="rounded px-1 text-sm disabled:opacity-40"
          aria-label={getUiMessage(language, "slicer.clearFilter")} title={getUiMessage(language, "slicer.clearFilter")} disabled={!object.readModel?.clearCommand || !object.readModel.selectionActive}
          onPointerDown={event => event.stopPropagation()} onClick={() => {const command = object.readModel?.clearCommand; if (command) dispatchCommand(command);}}><ClearFilterIcon /></button>
      </div>
      {object.readModel?.isBusy ? <p role="status" className="px-2 py-1 text-xs text-fg-secondary">{getUiMessage(language, "slicer.filtering")}</p> : null}
      {object.readModel?.lastError ? <p role="alert" className="px-2 py-1 text-xs text-danger">{object.readModel.lastError.message}</p> : null}
      {object.timeline ? <div className="flex flex-1 flex-col gap-2 overflow-auto p-2">
        <select aria-label={getUiMessage(language, "timeline.level")} value={object.timeline.level} className="self-start rounded border border-border-strong px-2 py-1 text-xs"
          disabled={!object.timeline.levelOptions.some(option => option.command)} onChange={event => {const command = object.timeline?.levelOptions.find(option => option.level === event.target.value)?.command; if (command) dispatchCommand(command);}}>
          {object.timeline.levelOptions.map(option => <option key={option.level} value={option.level}>{getUiMessage(language, `timeline.level.${option.level}`)}</option>)}
        </select>
        <div className="flex gap-1 overflow-auto py-2">{object.timeline.buckets.map(bucket => <button key={bucket.key} type="button"
          data-testid={`workbook-timeline-bucket-${bucket.key}`} aria-pressed={bucket.selected} disabled={!bucket.selectCommand}
          className={`shrink-0 rounded border px-3 py-2 text-xs ${bucket.selected ? "border-accent/50 bg-accent-subtle text-accent-hover" : "border-border bg-surface text-fg-secondary"}`}
          onClick={event => {const command = event.shiftKey ? bucket.extendCommand : bucket.selectCommand; if (command) dispatchCommand(command);}}>{bucket.label}</button>)}</div>
        <p className="text-xs text-fg-muted">{getUiMessage(language, "timeline.rangeHint")}</p>
      </div> : <div className="flex flex-1 flex-col gap-1 overflow-auto p-2">
        {object.readError ? <p role="alert" className="text-xs text-danger">{object.readError}</p> : !object.readModel ? <p role="status" className="text-xs text-fg-muted">{getUiMessage(language, "slicer.unavailable")}</p> : object.members.map(member =>
          <button key={member.key} type="button" aria-pressed={member.selected} disabled={!member.selectCommand}
            className={`rounded border px-2 py-1 text-left text-xs disabled:opacity-40 ${member.selected ? "border-accent/50 bg-accent-subtle text-accent-hover" : "border-border bg-surface text-fg-secondary"}`}
            onClick={event => {const command = event.ctrlKey || event.metaKey ? member.toggleCommand : member.selectCommand; if (command) dispatchCommand(command);}}>
            {member.label ?? getUiMessage(language, "filterMenu.blanks")}
          </button>)}
      </div>}
      {object.readModel ? <p aria-live="polite" className="shrink-0 border-t px-2 py-1 text-xs text-fg-secondary" data-testid={`workbook-slicer-summary-${object.id}`}>
        {object.readModel.selectionActive ? getUiMessage(language, "slicer.filteredSummary", {selected: object.readModel.selectedCount, total: object.readModel.memberCount})
          : getUiMessage(language, "slicer.allItems")}
      </p> : null}
      </>}
    </SheetObjectFrame>;
}
