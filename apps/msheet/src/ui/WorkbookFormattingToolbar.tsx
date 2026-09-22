import {getWorkbookFormulaSuggestionsReadModel} from "./spreadsheet-ui-session";
import {FormulaSuggestionPicker} from "./formula-suggestion-picker";
import {useMountedRef} from "./use-mounted-ref";
import {WorkbookToolbar} from "./WorkbookToolbar";
import {WorkbookNumberFormatControls} from "./WorkbookNumberFormatControls";
import {getWorkbookTrimWhitespaceReadModel} from "./spreadsheet-ui-session";
import {WorkbookPasteSpecialControls} from "./WorkbookPasteSpecialControls";
import {WorkbookStructuralControls} from "./WorkbookStructuralControls";
import {useSyncExternalStore, type ReactNode} from "react";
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
const styleClasses = {bold: "font-bold", italic: "italic", underline: "underline", strikethrough: "line-through"};
const horizontalLabels = {left: "toolbar.alignLeft", center: "toolbar.alignCenter", right: "toolbar.alignRight"} as const;
const verticalLabels = {top: "toolbar.alignTop", middle: "toolbar.alignMiddle", bottom: "toolbar.alignBottom"} as const;
const formatLabels = {currency: "toolbar.currencyFormat", percent: "toolbar.percentFormat", decreaseDecimalPlaces: "toolbar.decreaseDecimalPlaces", increaseDecimalPlaces: "toolbar.increaseDecimalPlaces"} as const;

/** Presentation over semantic formatting descriptors; session owns the selection. */
export function WorkbookFormattingToolbar({session, displayLanguage, onOutcome, onError, returnFocusToGrid, onOpenConditionalFormat}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onOpenConditionalFormat?: () => void;
  onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarFormattingReadModel(snapshot);
  const filter = getWorkbookToolbarFilterReadModel(snapshot), trim = getWorkbookTrimWhitespaceReadModel(snapshot);
  const clear = getWorkbookToolbarClearReadModel(snapshot);
  const borders = getWorkbookToolbarBordersReadModel(snapshot);
  const {t} = getUiStrings(displayLanguage), mounted = useMountedRef();
  const run = (command: Parameters<WorkbookSession["execute"]>[0]) => {
    void session.execute(command).then(result => {if (mounted.current) onOutcome(result);}).catch(error => {if (mounted.current) onError(error);});
    returnFocusToGrid();
  };
  const buttonClass = (active: boolean) => `min-w-8 rounded px-2 py-1 text-sm disabled:opacity-40 ${active ? "bg-blue-100 text-blue-800" : "hover:bg-gray-100"}`;
  const commandButton = (key: string | number, label: UiMessageKey, option: {active?: boolean; enabled: boolean; command: Parameters<WorkbookSession["execute"]>[0]}, content: ReactNode) =>
    <button key={key} type="button" title={t(label)} aria-label={t(label)} aria-pressed={option.active} disabled={!option.enabled}
      className={buttonClass(option.active ?? false)} onClick={() => run(option.command)}>{content}</button>;
  return <WorkbookToolbar label={t("toolbar.group.numberFont")} primaryLabel={t("toolbar.group.numberFont")} moreLabel={t("toolbar.moreTools")} testId="workbook-formatting-toolbar" primary={<>
    <WorkbookNumberFormatControls snapshot={snapshot} model={model} displayLanguage={displayLanguage} onCommand={run} />
    {model.textStyles.map(option => commandButton(option.style, styleLabels[option.style], option,
      <span className={styleClasses[option.style]}>{option.style[0].toUpperCase()}</span>))}
    {model.displayFormatShortcuts.map(option => commandButton(option.id, formatLabels[option.id], option,
      option.id === "currency" ? model.resolvedCurrencySymbol : option.id === "percent" ? "%" : option.id === "decreaseDecimalPlaces" ? "−.0" : "+.0"))}
  </>}>
    <WorkbookFontColorControls returnFocusToGrid={returnFocusToGrid} session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} />
    {onOpenConditionalFormat ? <button data-testid="workbook-conditional-format-open" type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100" onClick={onOpenConditionalFormat}>{t("conditionalFormat.title")}</button> : null}
    <select aria-label={t("toolbar.borders.label")} className="mx-1 w-28 rounded border border-gray-200 px-2 py-1 text-sm disabled:opacity-40" value="" disabled={!borders.presets.some(option => option.enabled)}
      onChange={event => {const option = borders.presets.find(option => option.preset === event.target.value); if (option?.enabled) run(option.command);}}>
      <option value="" disabled>{t("toolbar.borders.label")}</option>
      {borders.presets.map(option => <option key={option.preset} value={option.preset} disabled={!option.enabled}>{t(`toolbar.border.${option.preset}`)}</option>)}
    </select>
    <WorkbookBorderStyleControls session={session} displayLanguage={displayLanguage} onError={onError} />
    <span className="mx-1 h-5 border-l border-gray-300" />
    {model.horizontalAligns.map(option => commandButton(option.align, horizontalLabels[option.align], option, ({left: "⇤", center: "↔", right: "⇥"})[option.align]))}
    {model.verticalAligns.map(option => commandButton(option.verticalAlign, verticalLabels[option.verticalAlign], option, ({top: "↑", middle: "↕", bottom: "↓"})[option.verticalAlign]))}
    <select aria-label={t("toolbar.textWrapping.label")} className="mx-1 rounded border border-gray-200 px-2 py-1 text-sm disabled:opacity-40" value={model.currentWrapStyle} disabled={!model.enabled}
      onChange={event => {const option = model.wrapStyles.find(option => option.wrapStyle === event.target.value); if (option) run(option.command);}}>
      {model.wrapStyles.map(option => <option key={option.wrapStyle} value={option.wrapStyle}>{t(`toolbar.textWrapping.${option.wrapStyle}`)}</option>)}
    </select>
    <WorkbookPasteSpecialControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    <FormulaSuggestionPicker displayLanguage={displayLanguage}
      commands={getWorkbookFormulaSuggestionsReadModel(snapshot).options.map(option => ({id: `formula-suggestion-${option.function}`,
        label: t(option.function === "sum" ? "formulaSuggestions.autoSum" : `formulaSuggestions.${option.function}`), enabled: option.enabled,
        shortcut: option.function === "sum" ? "Alt+=" : undefined, command: option.function}))}
      onCommand={command => {session.startFormulaSuggestion(command);}} />
    <WorkbookStructuralControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    <WorkbookMergeControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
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
  </WorkbookToolbar>;
}
