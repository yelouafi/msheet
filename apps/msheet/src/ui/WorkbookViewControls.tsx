import {useMountedRef} from "./use-mounted-ref";
import {ToolbarPopover} from "./ToolbarPopover";
import {toggleWorkbookSplit} from "./workbook-split-controls";
import {getWorkbookToolbarSheetViewReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {useRef, useState, useSyncExternalStore} from "react";
import type {WorkbookGridView} from "./spreadsheet-ui-renderer";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookViewControls({session, onOutcome, onError, view, showFormulaBar, setShowFormulaBar, editing, displayLanguage, returnFocusToSheet}: {
  session: WorkbookSession; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
  view: WorkbookGridView; showFormulaBar: boolean; setShowFormulaBar: (visible: boolean) => void;
  editing: boolean; displayLanguage?: DisplayLanguageSetting; returnFocusToSheet: () => void;
}) {
  const model = useSyncExternalStore(view.subscribe, view.snapshot), {t} = getUiStrings(displayLanguage);
  const sessionSnapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const split = getWorkbookToolbarSheetViewReadModel(sessionSnapshot).split;
  const [busy, setBusy] = useState(false), pending = useRef(false), mounted = useMountedRef();
  const toggleSplit = async (axis: "horizontal" | "vertical") => {
    if (!split.enabled || pending.current) return;
    pending.current = true; setBusy(true);
    try {
      if (await toggleWorkbookSplit(session, view, axis, () => mounted.current, onOutcome)) returnFocusToSheet();
    } catch (error) {if (mounted.current) onError(error);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  // Escape returns focus to the sheet, not to the trigger.
  return <ToolbarPopover testId="workbook-view-controls" label={t("menu.view")} dialogLabel={t("menu.view")} onReturnFocus={returnFocusToSheet} className="min-w-64">
    {/* An option that applies returns focus to the sheet and closes the popover; zoom steps keep it open. */}
    {close => <div className="space-y-3">
      <div role="group" aria-label={t("status.zoomControls")} className="flex items-center gap-2">
        <button type="button" aria-label={t("status.zoomOut")} disabled={!model.canZoomOut} onClick={() => view.stepZoom(-1)} className="rounded px-2 py-1 hover:bg-gray-100 disabled:opacity-40">−</button>
        <input type="range" min="50" max="200" step="10" value={model.zoomPercent} aria-label={t("status.zoomSlider")} className="w-28"
          onChange={event => view.setZoom(Number(event.currentTarget.value))} />
        <button type="button" aria-label={t("status.zoomIn")} disabled={!model.canZoomIn} onClick={() => view.stepZoom(1)} className="rounded px-2 py-1 hover:bg-gray-100 disabled:opacity-40">+</button>
        <button type="button" aria-label={t("status.resetZoom")} disabled={!model.canResetZoom} onClick={() => view.setZoom(100)}
          className="rounded px-2 py-1 text-sm hover:bg-gray-100">{model.zoomPercent}%</button>
      </div>
      <div className="space-y-1" role="radiogroup" aria-label={t("menu.view")}>{(["normal", "page-layout", "page-break-preview"] as const).map(mode =>
        <label key={mode} className="flex items-center gap-2 text-sm"><input type="radio" name="workbook-page-view" checked={model.worksheetViewMode === mode}
          onChange={() => {close(); view.setWorksheetViewMode(mode); returnFocusToSheet();}} />{t(mode === "normal" ? "view.normal" : mode === "page-layout" ? "view.pageLayout" : "view.pageBreakPreview")}</label>
      )}</div>
      {(["horizontal", "vertical"] as const).map(axis => <label key={axis} className="flex items-center gap-2 text-sm"><input type="checkbox"
        checked={model.splitPreference[axis === "horizontal" ? "horizontalRatio" : "verticalRatio"] !== null} disabled={!split.enabled || busy}
        onChange={() => {close(); void toggleSplit(axis);}} />{t(axis === "horizontal" ? "view.splitHorizontally" : "view.splitVertically")}</label>)}
      <button type="button" className="text-sm disabled:opacity-40" disabled={busy || model.splitPreference.horizontalRatio === null && model.splitPreference.verticalRatio === null}
        onClick={() => {close(); view.removeSplit(sessionSnapshot.activeSheetId); returnFocusToSheet();}}>{t("view.removeSplit")}</button>
      {([
        ["view.formulaBar", showFormulaBar, setShowFormulaBar],
        ["view.formulas", model.showFormulas, view.setShowFormulas],
        ["view.headings", model.showHeadings, view.setShowHeadings],
      ] as const).map(([label, checked, change]) => <label key={label} className="flex items-center gap-2 text-sm"><input type="checkbox" checked={checked} disabled={editing}
        onChange={event => {close(); change(event.currentTarget.checked); returnFocusToSheet();}} />{t(label)}</label>)}
    </div>}
  </ToolbarPopover>;
}
