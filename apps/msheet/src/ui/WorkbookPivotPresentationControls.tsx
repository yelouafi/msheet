import type {WorkbookPivotEditorCommand, WorkbookPivotEditorReadModel} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
const selectClass = "min-w-0 rounded border border-gray-300 px-2 py-1 text-xs";
export function WorkbookPivotPresentationControls({presentation, onCommand, displayLanguage}: {
  presentation: WorkbookPivotEditorReadModel["presentation"];
  onCommand: (command: WorkbookPivotEditorCommand | null) => void;
  displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), {grandTotals, reportLayout, itemLabels, style} = presentation;
  return <details className="rounded border border-gray-200 p-2" data-testid="workbook-pivot-presentation">
    <summary className="cursor-pointer font-semibold">{t("pivotTable.advancedOptions")}</summary>
    <div className="mt-2 flex flex-col gap-2">
      <label className="flex flex-col gap-1">{t("pivotTable.grandTotals")}
        <select data-testid="workbook-pivot-grand-totals" className={selectClass} value={grandTotals.mode} onChange={event => onCommand(grandTotals.options.find(option => option.mode === event.target.value)?.command ?? null)}>
          {grandTotals.options.map(option => <option key={option.mode} value={option.mode} disabled={!option.command}>{t(`pivotTable.grandTotals.${option.mode}`)}</option>)}
        </select>
      </label>
      <label className="flex flex-col gap-1">{t("pivotTable.reportLayout")}
        <select data-testid="workbook-pivot-report-layout" className={selectClass} value={reportLayout.layout} onChange={event => onCommand(reportLayout.options.find(option => option.layout === event.target.value)?.command ?? null)}>
          {reportLayout.options.map(option => <option key={option.layout} value={option.layout} disabled={!option.command}>{t(`pivotTable.reportLayout.${option.layout}`)}</option>)}
        </select>
      </label>
      <label className="flex flex-col gap-1">{t("pivotTable.itemLabels")}
        <select className={selectClass} value={String(itemLabels.repeat)} disabled={!itemLabels.isEffective}
          onChange={event => onCommand(itemLabels.options.find(option => String(option.repeat) === event.target.value)?.command ?? null)}>
          {itemLabels.options.map(option => <option key={String(option.repeat)} value={String(option.repeat)} disabled={!option.command}>{t(option.repeat ? "pivotTable.itemLabels.repeat" : "pivotTable.itemLabels.doNotRepeat")}</option>)}
        </select>
      </label>
      <label className="flex flex-col gap-1">{t("pivotTable.style")}
        <select data-testid="workbook-pivot-style" className={selectClass} value={style.styleId} onChange={event => onCommand(style.presets.find(option => option.styleId === event.target.value)?.command ?? null)}>
          {style.presets.map(option => <option key={option.styleId} value={option.styleId} disabled={!option.command}>{t(`pivotTable.style.${option.styleId}`)}</option>)}
        </select>
      </label>
      {style.options.map(option => <label key={option.id} className="flex items-center gap-2">
        <input type="checkbox" checked={option.checked} disabled={!style.isEffective || !option.command} onChange={() => onCommand(option.command)} />
        {t(`pivotTable.style.${option.id}`)}
      </label>)}
    </div>
  </details>;
}
