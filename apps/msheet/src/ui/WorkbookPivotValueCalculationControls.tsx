import {getWorkbookPivotValueCalculationReadModel, type WorkbookSession, type WorkbookPivotEditorCommand} from "./spreadsheet-ui-session";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select} from "./kit/inputs";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookPivotValueCalculationControls({session, pivotId, measureId, onCommand, displayLanguage}: {session: WorkbookSession;
  pivotId: string; measureId: string; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage);
  let model: ReturnType<typeof getWorkbookPivotValueCalculationReadModel>;
  try {model = getWorkbookPivotValueCalculationReadModel(session.snapshot(), pivotId, measureId);} catch {
    return <InlineError>{t("pivotTable.error.fieldUpdateFailed")}</InlineError>;
  }
  if (!model) return null;
  return <div className="flex flex-col gap-3" data-testid={`workbook-pivot-calculation-${measureId}`}>
    <Field label={t("pivotTable.showValuesAs")}>
      <Select value={model.kind}
        onChange={event => void onCommand(model!.kinds.find(option => option.kind === event.target.value)?.command ?? null)}>
        {model.kinds.map(option => <option key={option.kind} value={option.kind} disabled={!option.command}>{t(`pivotTable.showValuesAs.${option.kind}`)}</option>)}
      </Select>
    </Field>
    {model.needsField ? <Field label={t("pivotTable.baseField")}>
      <Select value={model.baseFieldId}
        onChange={event => void onCommand(model!.fields.find(option => option.id === event.target.value)?.command ?? null)}>
        {model.fields.map(option => <option key={option.id} value={option.id} disabled={!option.command}>{option.label}</option>)}
      </Select>
    </Field> : null}
    {model.needsItem ? <Field label={t("pivotTable.baseItem")}>
      <Select value={model.selectedItemKey}
        onChange={event => void onCommand(model!.items.find(option => option.key === event.target.value)?.command ?? null)}>
        {!model.selectedItemKey ? <option value="" disabled>—</option> : null}
        {model.items.map(option => <option key={option.key} value={option.key} disabled={!option.command}>
          {option.key === "previous" ? t("pivotTable.baseItem.previous") : option.key === "next" ? t("pivotTable.baseItem.next") : option.label ?? t("pivotTable.baseItem.blank")}
        </option>)}
      </Select>
    </Field> : null}
  </div>;
}
