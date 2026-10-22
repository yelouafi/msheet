import type {WorkbookPivotEditorCommand, WorkbookPivotEditorReadModel} from "./spreadsheet-ui-session";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {Select} from "./kit/inputs";
import {PanelSection} from "./kit/PanelShell";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookPivotPresentationControls({presentation, onCommand, displayLanguage}: {
  presentation: WorkbookPivotEditorReadModel["presentation"];
  onCommand: (command: WorkbookPivotEditorCommand | null) => void;
  displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), {grandTotals, reportLayout, itemLabels, style} = presentation;
  return <PanelSection title={t("pivotTable.advancedOptions")} collapsible testId="workbook-pivot-presentation">
    <Field label={t("pivotTable.grandTotals")}>
      <Select data-testid="workbook-pivot-grand-totals" value={grandTotals.mode} onChange={event => onCommand(grandTotals.options.find(option => option.mode === event.target.value)?.command ?? null)}>
        {grandTotals.options.map(option => <option key={option.mode} value={option.mode} disabled={!option.command}>{t(`pivotTable.grandTotals.${option.mode}`)}</option>)}
      </Select>
    </Field>
    <Field label={t("pivotTable.reportLayout")}>
      <Select data-testid="workbook-pivot-report-layout" value={reportLayout.layout} onChange={event => onCommand(reportLayout.options.find(option => option.layout === event.target.value)?.command ?? null)}>
        {reportLayout.options.map(option => <option key={option.layout} value={option.layout} disabled={!option.command}>{t(`pivotTable.reportLayout.${option.layout}`)}</option>)}
      </Select>
    </Field>
    <Field label={t("pivotTable.itemLabels")}>
      <Select value={String(itemLabels.repeat)} disabled={!itemLabels.isEffective}
        onChange={event => onCommand(itemLabels.options.find(option => String(option.repeat) === event.target.value)?.command ?? null)}>
        {itemLabels.options.map(option => <option key={String(option.repeat)} value={String(option.repeat)} disabled={!option.command}>{t(option.repeat ? "pivotTable.itemLabels.repeat" : "pivotTable.itemLabels.doNotRepeat")}</option>)}
      </Select>
    </Field>
    <Field label={t("pivotTable.style")}>
      <Select data-testid="workbook-pivot-style" value={style.styleId} onChange={event => onCommand(style.presets.find(option => option.styleId === event.target.value)?.command ?? null)}>
        {style.presets.map(option => <option key={option.styleId} value={option.styleId} disabled={!option.command}>{t(`pivotTable.style.${option.styleId}`)}</option>)}
      </Select>
    </Field>
    {style.options.map(option => <Checkbox key={option.id} checked={option.checked} disabled={!style.isEffective || !option.command}
      onChange={() => onCommand(option.command)} label={t(`pivotTable.style.${option.id}`)} />)}
  </PanelSection>;
}
