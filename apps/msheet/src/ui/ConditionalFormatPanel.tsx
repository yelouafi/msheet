import {ConditionalFormatPanelContent, type ConditionalFormatPanelProps} from "./ConditionalFormatPanelContent";
import {useConditionalFormatPanelModel} from "./use-conditional-format-panel-model";
import {useConditionalFormatSessionModel} from "./use-conditional-format-session-model";
import {useConditionalFormatRuleCommandModel} from "./use-conditional-format-rule-command-model";
import {useConditionalFormatSelectionModel} from "./use-conditional-format-selection-model";
import {useUiStrings} from "./ui-i18n";
export function ConditionalFormatPanel(props: ConditionalFormatPanelProps) {
  const panelModel = useConditionalFormatPanelModel(), conditionalFormatSession = useConditionalFormatSessionModel();
  const ruleCommandModel = useConditionalFormatRuleCommandModel(), {displayLanguage} = useUiStrings();
  const selectionStore = useConditionalFormatSelectionModel(panelModel.viewModel.rangeSeparator);
  return <ConditionalFormatPanelContent {...props} displayLanguage={displayLanguage} panelModel={panelModel}
    conditionalFormatSession={conditionalFormatSession} ruleCommandModel={ruleCommandModel} selectionStore={selectionStore} />;
}
