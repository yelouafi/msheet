import {getWorkbookFormulaSuggestionsReadModel} from "./spreadsheet-ui-session";
import {FormulaSuggestionPicker} from "./formula-suggestion-picker";
import {useMountedRef} from "./use-mounted-ref";
import {WorkbookToolbar, ToolbarAdaptiveGroup} from "./WorkbookToolbar";
import {WorkbookFontControls} from "./WorkbookFontControls";
import {WorkbookToolbarMenu} from "./WorkbookToolbarMenu";
import {ToolButton, Separator} from "./toolbar-primitives";
import {MenuItem} from "./kit/Menu";
import {BoldIcon, ItalicIcon, UnderlineIcon, StrikethroughIcon, AlignIcon, VerticalAlignIcon, WrapStyleIcon, GridlinesIcon, FilterIcon, ClearFilterIcon, ConditionalFormatIcon, TrimWhitespaceIcon} from "./icons";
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
const horizontalLabels = {left: "toolbar.alignLeft", center: "toolbar.alignCenter", right: "toolbar.alignRight"} as const;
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
        {model.textStyles.map(option => {const Icon = styleIcons[option.style], button = commandButton(option.style, styleLabels[option.style], option, <Icon />, `format-${option.style}`); return option.style === "underline" || option.style === "strikethrough" ? <ToolbarAdaptiveGroup key={option.style} priority="compact">{button}</ToolbarAdaptiveGroup> : button;})}
        <ToolbarAdaptiveGroup priority="compact">
          <WorkbookFontColorControls inlineFonts returnFocusToGrid={returnFocusToGrid} session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} />
          {onOpenConditionalFormat ? <ToolButton testId="workbook-conditional-format-open" title={t("conditionalFormat.title")} disabled={!model.enabled} onClick={onOpenConditionalFormat}><ConditionalFormatIcon /></ToolButton> : null}
          <WorkbookToolbarMenu testId="workbook-toolbar-borders" label={t("toolbar.borders.label")} icon={<GridlinesIcon />} disabled={!borders.enabled}>
            {borders.presets.map(option => <MenuItem key={option.preset} disabled={!option.enabled}
              onClick={() => run(option.command)}>{t(`toolbar.border.${option.preset}`)}</MenuItem>)}
          </WorkbookToolbarMenu>
        </ToolbarAdaptiveGroup>
        </div>
        <ToolbarAdaptiveGroup priority="compact" label={t("toolbar.group.alignment")}>
          <Separator />
          {model.horizontalAligns.map(option => commandButton(option.align, horizontalLabels[option.align], option, <AlignIcon type={option.align} />))}
          <WorkbookToolbarMenu label={t("toolbar.group.alignment")} icon={<VerticalAlignIcon type={model.activeCellFormat?.verticalAlign ?? "bottom"} />} disabled={!model.enabled}>
            {model.verticalAligns.map(option => <MenuItem key={option.verticalAlign} role="menuitemradio" checked={option.active} disabled={!option.enabled}
              icon={<VerticalAlignIcon type={option.verticalAlign} />} onClick={() => run(option.command)}>{t(verticalLabels[option.verticalAlign])}</MenuItem>)}
          </WorkbookToolbarMenu>
          <WorkbookToolbarMenu label={t("toolbar.textWrapping.label")} icon={<WrapStyleIcon value={model.currentWrapStyle} />} disabled={!model.enabled}>
            {model.wrapStyles.map(option => <MenuItem key={option.wrapStyle} role="menuitemradio" checked={option.active} disabled={!option.enabled}
              icon={<WrapStyleIcon value={option.wrapStyle} />} onClick={() => run(option.command)}>{t(`toolbar.textWrapping.${option.wrapStyle}`)}</MenuItem>)}
          </WorkbookToolbarMenu>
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
    </>} />;
}
