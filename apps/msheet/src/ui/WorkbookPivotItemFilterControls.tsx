import {useState} from "react";
import {getWorkbookPivotItemFilterReadModel, type WorkbookSession, type WorkbookPivotEditorCommand} from "./spreadsheet-ui-session";
import {Checkbox} from "./kit/Checkbox";
import {InlineError} from "./kit/InlineError";
import {TextInput} from "./kit/inputs";
import {PanelSection} from "./kit/PanelShell";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookPivotItemFilterControls({session, pivotId, filterId, onCommand, displayLanguage}: {session: WorkbookSession;
  pivotId: string; filterId: string; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage);
  return <PanelSection title={t("pivotTable.area.filters")} collapsible className="w-full" testId={`workbook-pivot-filter-${filterId}`}>
    <Content session={session} pivotId={pivotId} filterId={filterId} onCommand={onCommand} displayLanguage={displayLanguage} />
  </PanelSection>;
}
function Content({session, pivotId, filterId, onCommand, displayLanguage}: {session: WorkbookSession; pivotId: string; filterId: string;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), [search, setSearch] = useState("");
  let model: ReturnType<typeof getWorkbookPivotItemFilterReadModel>;
  try {model = getWorkbookPivotItemFilterReadModel(session.snapshot(), pivotId, filterId);} catch {
    return <InlineError>{t("pivotTable.error.fieldUpdateFailed")}</InlineError>;
  }
  if (!model) return null;
  const all = model.allSelected, some = model.someSelected;
  return <>
    <TextInput value={search} aria-label={t("filterMenu.searchLabel", {label: model.fieldName})}
      placeholder={t("filterMenu.searchPlaceholder")} onChange={event => setSearch(event.target.value)} />
    <Checkbox checked={all} ref={node => {if (node) node.indeterminate = some && !all;}} label={t("filterMenu.selectAllCheckbox")}
      disabled={!model.allCommand} onChange={event => void onCommand(event.target.checked ? model!.allCommand : model!.noneCommand)} />
    <div className="flex max-h-48 flex-col gap-1 overflow-y-auto">
      {model.members.filter(member => (member.label ?? t("pivotTable.baseItem.blank")).toLocaleLowerCase().includes(search.toLocaleLowerCase())).map(member =>
        <Checkbox key={member.key} aria-label={member.label ?? t("pivotTable.baseItem.blank")} checked={member.selected} disabled={!member.command}
          onChange={() => void onCommand(member.command)} className="w-full"
          label={<span className="flex min-w-0 flex-1 gap-2"><span className="min-w-0 flex-1 break-words">{member.label ?? t("pivotTable.baseItem.blank")}</span>
            <span className="text-fg-muted">{member.count}</span></span>} />)}
    </div>
  </>;
}
