import {useState} from "react";
import {getWorkbookPivotAxisPresentationReadModel, type WorkbookSession, type WorkbookPivotEditorCommand} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
function Settings({field, onCommand, displayLanguage}: {
  field: NonNullable<ReturnType<typeof getWorkbookPivotAxisPresentationReadModel>>; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>;
  displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  return <div className="flex w-full flex-col gap-2 py-1 text-xs">
    <label className="flex flex-col gap-1">{t("pivotTable.sortField", {label: field.label})}
      <select className="rounded border border-gray-300 p-1" value={field.sort.selectedKey}
        onChange={event => void onCommand(field.sort.options.find(option => option.key === event.target.value)?.command ?? null)}>
        {field.sort.options.map(option => <option key={option.key} value={option.key} disabled={!option.command}>
          {option.kind === "source" ? t("pivotTable.sort.none") : t(`pivotTable.sort.${option.kind}`, {measure: option.measure})}
        </option>)}
      </select>
    </label>
    <label className="flex flex-col gap-1">{t("pivotTable.subtotalsFor", {label: field.label})}
      <select className="rounded border border-gray-300 p-1" value={field.subtotal.mode}
        onChange={event => void onCommand(field.subtotal.options.find(option => option.mode === event.target.value)?.command ?? null)}>
        {field.subtotal.options.map(option => <option key={option.mode} value={option.mode} disabled={!option.command}>{t(`pivotTable.subtotal.${option.mode}`)}</option>)}
      </select>
    </label>
    <label className="flex items-center gap-2"><input type="checkbox" checked={field.showItemsWithNoData.checked} disabled={!field.showItemsWithNoData.command}
      onChange={() => void onCommand(field.showItemsWithNoData.command)} />{t("pivotTable.showItemsWithNoData")}</label>
  </div>;
}

export function WorkbookPivotAxisPresentationControls({session, pivotId, fieldId, label, onCommand, displayLanguage}: {
  session: WorkbookSession; pivotId: string; fieldId: string; label: string;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), [expanded, setExpanded] = useState(false);
  let field: ReturnType<typeof getWorkbookPivotAxisPresentationReadModel> = null, failed = false;
  if (expanded) {try {field = getWorkbookPivotAxisPresentationReadModel(session.snapshot(), pivotId, fieldId);} catch {failed = true;}}
  return <details className="w-full text-xs" onToggle={event => setExpanded(event.currentTarget.open)} data-testid={`workbook-pivot-axis-presentation-${fieldId}`}>
    <summary className="cursor-pointer py-1 font-medium">{t("pivotTable.axisSettingsFor", {label})}</summary>
    {failed ? <p role="alert">{t("pivotTable.error.fieldUpdateFailed")}</p> : field ? <Settings field={field} onCommand={onCommand} displayLanguage={displayLanguage} /> : null}
  </details>;
}
