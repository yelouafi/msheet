import {getWorkbookPivotAxisPresentationReadModel, type WorkbookSession, type WorkbookPivotEditorCommand} from "./spreadsheet-ui-session";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select} from "./kit/inputs";
import {PanelSection} from "./kit/PanelShell";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
function Settings({session, pivotId, fieldId, onCommand, displayLanguage}: {
  session: WorkbookSession; pivotId: string; fieldId: string; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>;
  displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  let field: ReturnType<typeof getWorkbookPivotAxisPresentationReadModel>;
  try {field = getWorkbookPivotAxisPresentationReadModel(session.snapshot(), pivotId, fieldId);} catch {return <InlineError>{t("pivotTable.error.fieldUpdateFailed")}</InlineError>;}
  if (!field) return null;
  return <>
    <Field label={t("pivotTable.sortField", {label: field.label})}>
      <Select value={field.sort.selectedKey}
        onChange={event => void onCommand(field.sort.options.find(option => option.key === event.target.value)?.command ?? null)}>
        {field.sort.options.map(option => <option key={option.key} value={option.key} disabled={!option.command}>
          {option.kind === "source" ? t("pivotTable.sort.none") : t(`pivotTable.sort.${option.kind}`, {measure: option.measure})}
        </option>)}
      </Select>
    </Field>
    <Field label={t("pivotTable.subtotalsFor", {label: field.label})}>
      <Select value={field.subtotal.mode}
        onChange={event => void onCommand(field.subtotal.options.find(option => option.mode === event.target.value)?.command ?? null)}>
        {field.subtotal.options.map(option => <option key={option.mode} value={option.mode} disabled={!option.command}>{t(`pivotTable.subtotal.${option.mode}`)}</option>)}
      </Select>
    </Field>
    <Checkbox checked={field.showItemsWithNoData.checked} disabled={!field.showItemsWithNoData.command}
      onChange={() => void onCommand(field.showItemsWithNoData.command)} label={t("pivotTable.showItemsWithNoData")} />
  </>;
}

export function WorkbookPivotAxisPresentationControls({session, pivotId, fieldId, title, open, onOpenChange, onCommand, displayLanguage}: {
  session: WorkbookSession; pivotId: string; fieldId: string; title: string; open?: boolean; onOpenChange?(open: boolean): void;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  return <PanelSection title={title} collapsible open={open} onOpenChange={onOpenChange} className="w-full" testId={`workbook-pivot-axis-presentation-${fieldId}`}>
    <Settings session={session} pivotId={pivotId} fieldId={fieldId} onCommand={onCommand} displayLanguage={displayLanguage} />
  </PanelSection>;
}
