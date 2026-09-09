import {getWorkbookTrimWhitespaceReadModel} from "./spreadsheet-ui-session";
import {WorkbookPasteSpecialControls} from "./WorkbookPasteSpecialControls";
import {WorkbookStructuralControls} from "./WorkbookStructuralControls";
import {useEffect, useRef, useSyncExternalStore} from "react";
import {getWorkbookToolbarFilterReadModel, getWorkbookToolbarClearReadModel, getWorkbookToolbarBordersReadModel, getWorkbookToolbarFormattingReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {WorkbookTableControls} from "./WorkbookTableControls";
import {WorkbookCreateTableControls} from "./WorkbookCreateTableControls";
import {WorkbookSheetViewControls} from "./WorkbookSheetViewControls";
import {WorkbookMergeControls} from "./WorkbookMergeControls";
import {WorkbookFontColorControls} from "./WorkbookFontColorControls";
import {WorkbookBorderStyleControls} from "./WorkbookBorderStyleControls";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

const styleLabels = {bold: "toolbar.bold", italic: "toolbar.italic", underline: "toolbar.underline", strikethrough: "toolbar.strikethrough"} as const satisfies Record<string, UiMessageKey>;
const horizontalLabels = {left: "toolbar.alignLeft", center: "toolbar.alignCenter", right: "toolbar.alignRight"} as const;
const verticalLabels = {top: "toolbar.alignTop", middle: "toolbar.alignMiddle", bottom: "toolbar.alignBottom"} as const;
const formatLabels = {currency: "toolbar.currencyFormat", percent: "toolbar.percentFormat", decreaseDecimalPlaces: "toolbar.decreaseDecimalPlaces", increaseDecimalPlaces: "toolbar.increaseDecimalPlaces"} as const;

/** Presentation over semantic formatting descriptors; session owns the selection. */
export function WorkbookFormattingToolbar({session, displayLanguage, onOutcome, onError, returnFocusToGrid}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarFormattingReadModel(snapshot);
  const filter = getWorkbookToolbarFilterReadModel(snapshot), trim = getWorkbookTrimWhitespaceReadModel(snapshot);
  const clear = getWorkbookToolbarClearReadModel(snapshot);
  const borders = getWorkbookToolbarBordersReadModel(snapshot);
  const {t} = getUiStrings(displayLanguage), mounted = useRef(true);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const run = (command: Parameters<WorkbookSession["execute"]>[0]) => {
    void session.execute(command).then(result => {if (mounted.current) onOutcome(result);}).catch(error => {if (mounted.current) onError(error);});
    returnFocusToGrid();
  };
  const buttonClass = (active: boolean) => `min-w-8 rounded px-2 py-1 text-sm disabled:opacity-40 ${active ? "bg-blue-100 text-blue-800" : "hover:bg-gray-100"}`;
  return <div className="flex shrink-0 flex-wrap items-center gap-1 border-b border-gray-200 px-2 py-1" data-testid="workbook-formatting-toolbar">
    <WorkbookPasteSpecialControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    <WorkbookStructuralControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    <WorkbookFontColorControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} />
    {model.textStyles.map(option => <button key={option.style} type="button" title={t(styleLabels[option.style])} aria-label={t(styleLabels[option.style])}
      aria-pressed={option.active} disabled={!option.enabled} className={buttonClass(option.active)} onClick={() => run(option.command)}>
      <span style={{fontWeight: option.style === "bold" ? "bold" : undefined, fontStyle: option.style === "italic" ? "italic" : undefined,
        textDecoration: option.style === "underline" ? "underline" : option.style === "strikethrough" ? "line-through" : undefined}}>{option.style[0].toUpperCase()}</span>
    </button>)}
    <span className="mx-1 h-5 border-l border-gray-300" />
    {model.horizontalAligns.map(option => <button key={option.align} type="button" title={t(horizontalLabels[option.align])} aria-label={t(horizontalLabels[option.align])}
      aria-pressed={option.active} disabled={!option.enabled} className={buttonClass(option.active)} onClick={() => run(option.command)}>{({left: "⇤", center: "↔", right: "⇥"})[option.align]}</button>)}
    {model.verticalAligns.map(option => <button key={option.verticalAlign} type="button" title={t(verticalLabels[option.verticalAlign])} aria-label={t(verticalLabels[option.verticalAlign])}
      aria-pressed={option.active} disabled={!option.enabled} className={buttonClass(option.active)} onClick={() => run(option.command)}>{({top: "↑", middle: "↕", bottom: "↓"})[option.verticalAlign]}</button>)}
    <select aria-label={t("toolbar.textWrapping.label")} className="mx-1 rounded border border-gray-200 px-2 py-1 text-sm disabled:opacity-40" value={model.currentWrapStyle} disabled={!model.enabled}
      onChange={event => {const option = model.wrapStyles.find(option => option.wrapStyle === event.target.value); if (option) run(option.command);}}>
      {model.wrapStyles.map(option => <option key={option.wrapStyle} value={option.wrapStyle}>{t(`toolbar.textWrapping.${option.wrapStyle}`)}</option>)}
    </select>
    <select aria-label={t("toolbar.borders.label")} className="mx-1 w-28 rounded border border-gray-200 px-2 py-1 text-sm disabled:opacity-40" value="" disabled={!borders.presets.some(option => option.enabled)}
      onChange={event => {const option = borders.presets.find(option => option.preset === event.target.value); if (option?.enabled) run(option.command);}}>
      <option value="" disabled>{t("toolbar.borders.label")}</option>
      {borders.presets.map(option => <option key={option.preset} value={option.preset} disabled={!option.enabled}>{t(`toolbar.border.${option.preset}`)}</option>)}
    </select>
    <WorkbookBorderStyleControls session={session} displayLanguage={displayLanguage} onError={onError} />
    <WorkbookMergeControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    {model.displayFormatShortcuts.map(option => <button key={option.id} type="button" title={t(formatLabels[option.id])} aria-label={t(formatLabels[option.id])}
      aria-pressed={option.active} disabled={!option.enabled} className={buttonClass(option.active)} onClick={() => run(option.command)}>
      {option.id === "currency" ? model.resolvedCurrencySymbol : option.id === "percent" ? "%" : option.id === "decreaseDecimalPlaces" ? "−.0" : "+.0"}
    </button>)}
    <select aria-label={t("toolbar.clearOptions")} className="w-32 rounded border border-gray-200 p-1 text-sm disabled:opacity-40" value="" disabled={!clear.enabled}
      onChange={event => {const option = clear.options.find(option => option.id === event.target.value); if (option?.enabled) run(option.command);}}>
      <option value="" disabled>{t("toolbar.clearOptions")}</option>
      {clear.options.map(option => <option key={option.id} value={option.id} disabled={!option.enabled}>{t(option.id === "content" ? "toolbar.clearContent" : option.id === "formatting" ? "toolbar.clearFormatting" : "toolbar.clearAll")}</option>)}
    </select>
    <button type="button" aria-pressed={filter.primary.active} disabled={!filter.primary.enabled} className={buttonClass(filter.primary.active)}
      onClick={() => {if (filter.primary.command) run(filter.primary.command);}}>{t(filter.primary.active ? "contextMenu.clearFilter" : "contextMenu.createFilter")}</button>
    <button type="button" data-testid="workbook-trim-whitespace" disabled={!trim.enabled} className={buttonClass(false)}
      onClick={() => {if (trim.command) run(trim.command);}}>{t("trimWhitespace.title")}</button>
    <WorkbookTableControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    <WorkbookCreateTableControls session={session} displayLanguage={displayLanguage} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    <WorkbookSheetViewControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
  </div>;
}
