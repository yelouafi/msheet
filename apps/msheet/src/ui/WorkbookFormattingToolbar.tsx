import {getWorkbookFormulaSuggestionsReadModel} from "./spreadsheet-ui-session";
import {FormulaSuggestionPicker} from "./formula-suggestion-picker";
import {useMountedRef} from "./use-mounted-ref";
import {WorkbookToolbar, ToolbarAdaptiveGroup} from "./WorkbookToolbar";
import {WorkbookFontControls} from "./WorkbookFontControls";
import {WorkbookToolbarMenu} from "./WorkbookToolbarMenu";
import {ToolButton, Separator} from "./toolbar-primitives";
import {getMenuItemClass} from "./menu-primitives";
import {BoldIcon, ItalicIcon, UnderlineIcon, StrikethroughIcon, AlignIcon, VerticalAlignIcon, WrapStyleIcon, GridlinesIcon, FilterIcon, ClearFilterIcon, ConditionalFormatIcon, TrimWhitespaceIcon} from "./icons";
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
const styleIcons = {bold: BoldIcon, italic: ItalicIcon, underline: UnderlineIcon, strikethrough: StrikethroughIcon};
const horizontalLabels = {left: "toolbar.alignLeft", center: "toolbar.alignCenter", right: "toolbar.alignRight"} as const;
const verticalLabels = {top: "toolbar.alignTop", middle: "toolbar.alignMiddle", bottom: "toolbar.alignBottom"} as const;
const formatLabels = {currency: "toolbar.currencyFormat", percent: "toolbar.percentFormat", decreaseDecimalPlaces: "toolbar.decreaseDecimalPlaces", increaseDecimalPlaces: "toolbar.increaseDecimalPlaces"} as const;

/** Presentation over semantic formatting descriptors; session owns the selection. */
export function WorkbookFormattingToolbar({session, displayLanguage, onOutcome, onError, returnFocusToGrid, onOpenConditionalFormat, leading, trailing, quickTools, children}: {
  leading?: ReactNode; trailing?: ReactNode; quickTools?: ReactNode; children?: ReactNode;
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
  const commandButton = (key: string | number, label: UiMessageKey, option: {active?: boolean; enabled: boolean; command: Parameters<WorkbookSession["execute"]>[0]}, content: ReactNode) =>
    <ToolButton key={key} title={t(label)} active={option.active} disabled={!option.enabled} onClick={() => run(option.command)}>{content}</ToolButton>;
  const advanced = <>
    <WorkbookBorderStyleControls session={session} displayLanguage={displayLanguage} onError={onError} />
    <WorkbookPasteSpecialControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    <WorkbookStructuralControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    <WorkbookMergeControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    <select aria-label={t("toolbar.clearOptions")} className="w-32 rounded border border-gray-200 p-1 text-sm disabled:opacity-40" value="" disabled={!clear.enabled}
      onChange={event => {const option = clear.options.find(option => option.id === event.target.value); if (option?.enabled) run(option.command);}}>
      <option value="" disabled>{t("toolbar.clearOptions")}</option>
      {clear.options.map(option => <option key={option.id} value={option.id} disabled={!option.enabled}>{t(option.id === "content" ? "toolbar.clearContent" : option.id === "formatting" ? "toolbar.clearFormatting" : "toolbar.clearAll")}</option>)}
    </select>
    <WorkbookTableControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    {!leading ? <WorkbookCreateTableControls session={session} displayLanguage={displayLanguage} onError={onError} returnFocusToGrid={returnFocusToGrid} /> : null}
    <WorkbookSheetViewControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
    {children}
  </>;
  return <WorkbookToolbar label={t(leading ? "toolbar.main" : "toolbar.group.numberFont")}
    moreLabel={t("toolbar.moreTools")} testId={leading ? "workbook-command-toolbar" : "workbook-formatting-toolbar"} trailing={trailing} aliasTestId={leading ? "workbook-formatting-toolbar" : undefined} primary={<>
      {leading ? <div role="group" aria-label={t("toolbar.group.historyClipboard")} className="flex items-center gap-1">{leading}</div> : null}
      <div className="flex items-center gap-1">
        <div role="group" aria-label={t("toolbar.group.numberFont")} className="flex items-center gap-1">
        <WorkbookNumberFormatControls snapshot={snapshot} model={model} displayLanguage={displayLanguage} onCommand={run} />
        <ToolbarAdaptiveGroup>{model.displayFormatShortcuts.map(option => commandButton(option.id, formatLabels[option.id], option,
          option.id === "currency" ? model.resolvedCurrencySymbol : option.id === "percent" ? "%" : option.id === "decreaseDecimalPlaces" ? "−.0" : "+.0"))}</ToolbarAdaptiveGroup>
        <WorkbookFontControls model={model} displayLanguage={displayLanguage} onCommand={run} />
        </div>
        <Separator />
        <div role="group" aria-label={t("toolbar.group.textStyle")} className="flex items-center gap-1">
        {model.textStyles.map(option => {const Icon = styleIcons[option.style], button = commandButton(option.style, styleLabels[option.style], option, <Icon />); return option.style === "underline" || option.style === "strikethrough" ? <ToolbarAdaptiveGroup key={option.style} priority="compact">{button}</ToolbarAdaptiveGroup> : button;})}
        <ToolbarAdaptiveGroup priority="compact">
          <WorkbookFontColorControls inlineFonts returnFocusToGrid={returnFocusToGrid} session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} />
          {onOpenConditionalFormat ? <ToolButton testId="workbook-conditional-format-open" title={t("conditionalFormat.title")} disabled={!model.enabled} onClick={onOpenConditionalFormat}><ConditionalFormatIcon /></ToolButton> : null}
          <WorkbookToolbarMenu label={t("toolbar.borders.label")} icon={<GridlinesIcon />} disabled={!borders.enabled}>
            {borders.presets.map(option => <button key={option.preset} type="button" role="menuitem" disabled={!option.enabled} className={getMenuItemClass({disabled: !option.enabled})}
              onClick={() => run(option.command)}>{t(`toolbar.border.${option.preset}`)}</button>)}
          </WorkbookToolbarMenu>
        </ToolbarAdaptiveGroup>
        </div>
        <ToolbarAdaptiveGroup priority="compact" label={t("toolbar.group.alignment")}>
          <Separator />
          {model.horizontalAligns.map(option => commandButton(option.align, horizontalLabels[option.align], option, <AlignIcon type={option.align} />))}
          <WorkbookToolbarMenu label={t("toolbar.group.alignment")} icon={<VerticalAlignIcon type={model.activeCellFormat?.verticalAlign ?? "bottom"} />} disabled={!model.enabled}>
            {model.verticalAligns.map(option => <button key={option.verticalAlign} type="button" role="menuitemradio" aria-checked={option.active} disabled={!option.enabled} className={getMenuItemClass({disabled: !option.enabled})}
              onClick={() => run(option.command)}><VerticalAlignIcon type={option.verticalAlign} />{t(verticalLabels[option.verticalAlign])}</button>)}
          </WorkbookToolbarMenu>
          <WorkbookToolbarMenu label={t("toolbar.textWrapping.label")} icon={<WrapStyleIcon value={model.currentWrapStyle} />} disabled={!model.enabled}>
            {model.wrapStyles.map(option => <button key={option.wrapStyle} type="button" role="menuitemradio" aria-checked={option.active} disabled={!option.enabled} className={getMenuItemClass({disabled: !option.enabled})}
              onClick={() => run(option.command)}><WrapStyleIcon value={option.wrapStyle} />{t(`toolbar.textWrapping.${option.wrapStyle}`)}</button>)}
          </WorkbookToolbarMenu>
          <Separator />
    <FormulaSuggestionPicker displayLanguage={displayLanguage}
      commands={getWorkbookFormulaSuggestionsReadModel(snapshot).options.map(option => ({id: `formula-suggestion-${option.function}`,
        label: t(option.function === "sum" ? "formulaSuggestions.autoSum" : `formulaSuggestions.${option.function}`), enabled: option.enabled,
        shortcut: option.function === "sum" ? "Alt+=" : undefined, command: option.function}))}
      onCommand={command => {session.startFormulaSuggestion(command);}} />
        </ToolbarAdaptiveGroup>
        <ToolbarAdaptiveGroup label={t("toolbar.group.dataInsert")}>
          <ToolButton title={t(filter.primary.active ? "contextMenu.clearFilter" : "contextMenu.createFilter")} active={filter.primary.active} disabled={!filter.primary.enabled}
            onClick={() => {if (filter.primary.command) run(filter.primary.command);}}>{filter.primary.active ? <ClearFilterIcon /> : <FilterIcon />}</ToolButton>
          <ToolButton title={t("trimWhitespace.title")} commandId="trim-whitespace" testId="workbook-trim-whitespace" disabled={!trim.enabled} onClick={() => {if (trim.command) run(trim.command);}}><TrimWhitespaceIcon /></ToolButton>
          {quickTools}
        </ToolbarAdaptiveGroup>
      </div>
    </>}>{advanced}</WorkbookToolbar>;
}
