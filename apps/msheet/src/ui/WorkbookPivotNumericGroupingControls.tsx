import {useEffect, useRef, useState} from "react";
import {getWorkbookPivotNumericGroupingReadModel, type WorkbookSession, type WorkbookPivotEditorCommand, type WorkbookPivotEditorReadModel} from "./spreadsheet-ui-session";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {NumberInput} from "./kit/inputs";
import {PanelSection} from "./kit/PanelShell";
import {useOwnedDraft} from "./kit/use-commit-field";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Grouping = NonNullable<WorkbookPivotEditorReadModel["areas"][number]["items"][number]["numericGrouping"]>;
/** Start, end and interval: a one-shot draft applied with its Apply button (the three bounds are validated together). */
export function WorkbookPivotNumericGroupingControls({grouping: eagerGrouping, session, pivotId, fieldId, open, onOpenChange, owner, onCommand, displayLanguage}: {
  grouping: Grouping; session: WorkbookSession; pivotId: string; fieldId: string; open?: boolean; onOpenChange?(open: boolean): void; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), active = useRef(owner); active.current = owner;
  const [own, setOwn] = useState(false), expanded = open ?? own, form = useRef<HTMLFormElement>(null);
  let grouping = eagerGrouping, failed = false;
  if (expanded) {try {grouping = getWorkbookPivotNumericGroupingReadModel(session.snapshot(), pivotId, fieldId) ?? eagerGrouping;} catch {failed = true;}}
  const [current, setDraft, reset, dirty] = useOwnedDraft(owner, {target: grouping.target, start: grouping.start, end: grouping.end, step: grouping.step});
  const settle = (committed: boolean) => {if (committed && active.current === owner) reset();};
  useEffect(() => {if (expanded) form.current?.querySelector<HTMLInputElement>("input")?.focus();}, [expanded]);
  return <PanelSection title={t("pivotTable.groupNumbers")} collapsible open={expanded} onOpenChange={next => {setOwn(next); onOpenChange?.(next);}} className="w-full"
    summary={grouping.active ? t("pivotTable.numericGrouping.active", {start: grouping.start, end: grouping.end, step: grouping.step}) : undefined}
    testId={`workbook-pivot-numeric-grouping-${fieldId}`}>
    {failed ? <InlineError>{t("pivotTable.error.fieldUpdateFailed")}</InlineError> : <form ref={form} className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target) {
      void onCommand({...current.target, edit: {kind: "numeric", start: current.start, end: current.end, step: current.step}}).then(settle);
    }}}>
      {(["start", "end", "step"] as const).map(key => <Field key={key} label={t(`pivotTable.numericGrouping.${key}`)}>
        <NumberInput required maxLength={256} value={current[key]} onChange={event => setDraft({...current, [key]: event.target.value})} />
      </Field>)}
      <div className="flex gap-2">
        <Button type="submit" size="sm" variant="primary" disabled={!grouping.target}>{t("pivotTable.apply")}</Button>
        {dirty ? <Button size="sm" onClick={reset}>{t("pivotTable.cancel")}</Button> : null}
        {grouping.clearCommand ? <Button size="sm" onClick={() => void onCommand(grouping.clearCommand).then(settle)}>{t("pivotTable.numericGrouping.clear")}</Button> : null}
      </div>
    </form>}
  </PanelSection>;
}
