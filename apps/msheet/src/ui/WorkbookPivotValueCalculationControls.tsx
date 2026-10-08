import {getWorkbookPivotValueCalculationReadModel, type WorkbookSession, type WorkbookPivotEditorCommand} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookPivotValueCalculationControls({session, pivotId, measureId, onCommand, displayLanguage}: {session: WorkbookSession;
  pivotId: string; measureId: string; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage);
  let model: ReturnType<typeof getWorkbookPivotValueCalculationReadModel>;
  try {model = getWorkbookPivotValueCalculationReadModel(session.snapshot(), pivotId, measureId);} catch {
    return <p role="alert">{t("pivotTable.error.fieldUpdateFailed")}</p>;
  }
  if (!model) return null;
  return <div className="flex flex-col gap-2 py-1" data-testid={`workbook-pivot-calculation-${measureId}`}>
    <label className="flex flex-col gap-1">{t("pivotTable.showValuesAs")}
      <select className="rounded border border-gray-300 p-1" value={model.kind}
        onChange={event => void onCommand(model!.kinds.find(option => option.kind === event.target.value)?.command ?? null)}>
        {model.kinds.map(option => <option key={option.kind} value={option.kind} disabled={!option.command}>{t(`pivotTable.showValuesAs.${option.kind}`)}</option>)}
      </select>
    </label>
    {model.needsField ? <label className="flex flex-col gap-1">{t("pivotTable.baseField")}
      <select className="rounded border border-gray-300 p-1" value={model.baseFieldId}
        onChange={event => void onCommand(model!.fields.find(option => option.id === event.target.value)?.command ?? null)}>
        {model.fields.map(option => <option key={option.id} value={option.id} disabled={!option.command}>{option.label}</option>)}
      </select>
    </label> : null}
    {model.needsItem ? <label className="flex flex-col gap-1">{t("pivotTable.baseItem")}
      <select className="rounded border border-gray-300 p-1" value={model.selectedItemKey}
        onChange={event => void onCommand(model!.items.find(option => option.key === event.target.value)?.command ?? null)}>
        {!model.selectedItemKey ? <option value="" disabled>—</option> : null}
        {model.items.map(option => <option key={option.key} value={option.key} disabled={!option.command}>
          {option.key === "previous" ? t("pivotTable.baseItem.previous") : option.key === "next" ? t("pivotTable.baseItem.next") : option.label ?? t("pivotTable.baseItem.blank")}
        </option>)}
      </select>
    </label> : null}
  </div>;
}
