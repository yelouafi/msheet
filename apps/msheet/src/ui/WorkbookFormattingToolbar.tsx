import {getWorkbookFormulaSuggestionsReadModel} from "./spreadsheet-ui-session";
import {FormulaSuggestionPicker} from "./formula-suggestion-picker";
import {useMountedRef} from "./use-mounted-ref";
import {WorkbookToolbar, ToolbarAdaptiveGroup} from "./WorkbookToolbar";
import {WorkbookFontControls} from "./WorkbookFontControls";
import {AlignmentButtons} from "./controls/AlignmentButtons";
import {WrapPicker} from "./controls/WrapPicker";
import {BorderPicker} from "./controls/BorderPicker";
import {UiLanguageProvider} from "./kit/ui-language";
import {WorkbookToolbarMenu} from "./WorkbookToolbarMenu";
import {ToolButton, Separator} from "./toolbar-primitives";
import {MenuItem} from "./kit/Menu";
import {BoldIcon, ItalicIcon, UnderlineIcon, StrikethroughIcon, VerticalAlignIcon, FilterIcon, ClearFilterIcon, ConditionalFormatIcon, TrimWhitespaceIcon, PercentageIcon, DecimalPlacesIcon} from "./icons";
import {WorkbookNumberFormatControls} from "./WorkbookNumberFormatControls";
import {getWorkbookTrimWhitespaceReadModel} from "./spreadsheet-ui-session";
import {useSyncExternalStore, type ReactNode} from "react";
import {getWorkbookToolbarFilterReadModel, getWorkbookToolbarBordersReadModel, getWorkbookToolbarFormattingReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {WorkbookFontColorControls} from "./WorkbookFontColorControls";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import {detectKeyboardPlatform, getWorkbookShortcutLabel} from "./workbook-shortcuts";
import type {DisplayLanguageSetting} from "./display-language";

const styleLabels = {bold: "toolbar.bold", italic: "toolbar.italic", underline: "toolbar.underline", strikethrough: "toolbar.strikethrough"} as const satisfies Record<string, UiMessageKey>;
const styleIcons = {bold: BoldIcon, italic: ItalicIcon, underline: UnderlineIcon, strikethrough: StrikethroughIcon};
const verticalLabels = {top: "toolbar.alignTop", middle: "toolbar.alignMiddle", bottom: "toolbar.alignBottom"} as const;
const formatLabels = {currency: "toolbar.currencyFormat", percent: "toolbar.percentFormat", decreaseDecimalPlaces: "toolbar.decreaseDecimalPlaces", increaseDecimalPlaces: "toolbar.increaseDecimalPlaces"} as const;

/** Presentation over semantic formatting descriptors; session owns the selection. */
export function WorkbookFormattingToolbar({session, displayLanguage, onOutcome, onError, returnFocusToGrid, onOpenConditionalFormat, leading, trailing, quickTools}: {
  leading?: ReactNode; trailing?: ReactNode; quickTools?: ReactNode;
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onOpenConditionalFormat?: () => void;
  onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarFormattingReadModel(snapshot);
  const filter = getWorkbookToolbarFilterReadModel(snapshot), trim = getWorkbookTrimWhitespaceReadModel(snapshot);
  const borders = getWorkbookToolbarBordersReadModel(snapshot);
  const {t} = getUiStrings(displayLanguage), mounted = useMountedRef();
  const run = (command: Parameters<WorkbookSession["execute"]>[0]) => {
    void session.execute(command).then(result => {if (mounted.current) onOutcome(result);}).catch(error => {if (mounted.current) onError(error);});
    returnFocusToGrid();
  };
  const platform = detectKeyboardPlatform();
  /** A tooltip names the command's shortcut from the shortcut tables, as `Bold (Ctrl+B)`. */
  const titled = (label: string, commandId: string) => {const shortcut = getWorkbookShortcutLabel(commandId, platform); return shortcut ? `${label} (${shortcut})` : label;};
  const commandButton = (key: string | number, label: UiMessageKey, option: {active?: boolean; enabled: boolean; command: Parameters<WorkbookSession["execute"]>[0]}, content: ReactNode, commandId?: string) =>
    <ToolButton key={key} title={commandId ? titled(t(label), commandId) : t(label)} active={option.active} disabled={!option.enabled} onClick={() => run(option.command)}>{content}</ToolButton>;
  return <UiLanguageProvider displayLanguage={displayLanguage}><WorkbookToolbar label={t(leading ? "toolbar.main" : "toolbar.group.numberFont")}
    moreLabel={t("toolbar.moreTools")} testId={leading ? "workbook-command-toolbar" : "workbook-formatting-toolbar"} trailing={trailing} aliasTestId={leading ? "workbook-formatting-toolbar" : undefined} primary={<>
      {leading ? <div role="group" aria-label={t("toolbar.group.historyClipboard")} className="flex items-center gap-1">{leading}</div> : null}
      <div className="flex items-center gap-1">
        <div role="group" aria-label={t("toolbar.group.numberFont")} className="flex items-center gap-1">
        <WorkbookNumberFormatControls snapshot={snapshot} model={model} displayLanguage={displayLanguage} onCommand={run} />
        <ToolbarAdaptiveGroup>{model.displayFormatShortcuts.map(option => commandButton(option.id, formatLabels[option.id], option,
          option.id === "currency" ? model.resolvedCurrencySymbol : option.id === "percent" ? <PercentageIcon /> : <DecimalPlacesIcon direction={option.id === "decreaseDecimalPlaces" ? "decrease" : "increase"} />))}</ToolbarAdaptiveGroup>
        <WorkbookFontControls model={model} onCommand={run} />
        </div>
        <Separator />
        <div role="group" aria-label={t("toolbar.group.textStyle")} className="flex items-center gap-1">
        {model.textStyles.map(option => {const Icon = styleIcons[option.style], button = commandButton(option.style, styleLabels[option.style], option, <Icon />, `format-${option.style}`); return option.style === "underline" || option.style === "strikethrough" ? <ToolbarAdaptiveGroup key={option.style} priority="compact">{button}</ToolbarAdaptiveGroup> : button;})}
        <ToolbarAdaptiveGroup priority="compact">
          <WorkbookFontColorControls inlineFonts returnFocusToGrid={returnFocusToGrid} session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} />
          {onOpenConditionalFormat ? <ToolButton testId="workbook-conditional-format-open" title={t("conditionalFormat.title")} disabled={!model.enabled} onClick={onOpenConditionalFormat}><ConditionalFormatIcon /></ToolButton> : null}
          <BorderPicker testId="workbook-toolbar-borders" presets={borders.presets} disabled={!borders.enabled} onSelect={option => run(option.command)} />
        </ToolbarAdaptiveGroup>
        </div>
        <ToolbarAdaptiveGroup priority="compact" label={t("toolbar.group.alignment")}>
          <Separator />
          <AlignmentButtons axis="horizontal" value={model.activeCellFormat?.align} disabled={!model.enabled}
            onSelect={align => {const option = model.horizontalAligns.find(candidate => candidate.align === align); if (option) run(option.command);}} />
          <WorkbookToolbarMenu label={t("toolbar.group.alignment")} icon={<VerticalAlignIcon type={model.activeCellFormat?.verticalAlign ?? "bottom"} />} disabled={!model.enabled}>
            {model.verticalAligns.map(option => <MenuItem key={option.verticalAlign} role="menuitemradio" checked={option.active} disabled={!option.enabled}
              icon={<VerticalAlignIcon type={option.verticalAlign} />} onClick={() => run(option.command)}>{t(verticalLabels[option.verticalAlign])}</MenuItem>)}
          </WorkbookToolbarMenu>
          <WrapPicker value={model.currentWrapStyle} disabled={!model.enabled}
            onChange={wrapStyle => {const option = model.wrapStyles.find(candidate => candidate.wrapStyle === wrapStyle); if (option) run(option.command);}} />
          <Separator />
    <FormulaSuggestionPicker displayLanguage={displayLanguage}
      commands={getWorkbookFormulaSuggestionsReadModel(snapshot).options.map(option => ({id: `formula-suggestion-${option.function}`,
        label: t(option.function === "sum" ? "formulaSuggestions.autoSum" : `formulaSuggestions.${option.function}`), enabled: option.enabled,
        shortcut: getWorkbookShortcutLabel(`formula-suggestion-${option.function}`, platform), command: option.function}))}
      onCommand={command => {session.startFormulaSuggestion(command);}} />
        </ToolbarAdaptiveGroup>
        <ToolbarAdaptiveGroup label={t("toolbar.group.dataInsert")}>
          <ToolButton title={t(filter.primary.active ? "contextMenu.clearFilter" : "contextMenu.createFilter")} active={filter.primary.active} disabled={!filter.primary.enabled}
            onClick={() => {if (filter.primary.command) run(filter.primary.command);}}>{filter.primary.active ? <ClearFilterIcon /> : <FilterIcon />}</ToolButton>
          <ToolButton title={t("trimWhitespace.title")} commandId="trim-whitespace" testId="workbook-trim-whitespace" disabled={!trim.enabled} onClick={() => {if (trim.command) run(trim.command);}}><TrimWhitespaceIcon /></ToolButton>
          {quickTools}
        </ToolbarAdaptiveGroup>
      </div>
    </>} /></UiLanguageProvider>;
}
