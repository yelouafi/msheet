import {useState} from "react";
import {getWorkbookPivotItemFilterReadModel, type WorkbookSession, type WorkbookPivotEditorCommand} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookPivotItemFilterControls({session, pivotId, filterId, onCommand, displayLanguage}: {session: WorkbookSession;
  pivotId: string; filterId: string; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), [expanded, setExpanded] = useState(false);
  return <details className="w-full text-xs" onToggle={event => setExpanded(event.currentTarget.open)} data-testid={`workbook-pivot-filter-${filterId}`}>
    <summary className="cursor-pointer py-1 font-medium">{t("pivotTable.area.filters")}</summary>
    {expanded ? <Content session={session} pivotId={pivotId} filterId={filterId} onCommand={onCommand} displayLanguage={displayLanguage} /> : null}
  </details>;
}
function Content({session, pivotId, filterId, onCommand, displayLanguage}: {session: WorkbookSession; pivotId: string; filterId: string;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), [search, setSearch] = useState("");
  let model: ReturnType<typeof getWorkbookPivotItemFilterReadModel>;
  try {model = getWorkbookPivotItemFilterReadModel(session.snapshot(), pivotId, filterId);} catch {
    return <p role="alert">{t("pivotTable.error.fieldUpdateFailed")}</p>;
  }
  if (!model) return null;
  const all = model.allSelected, some = model.someSelected;
  return <div className="flex flex-col gap-2 py-1">
    <input className="rounded border border-gray-300 p-1" value={search} aria-label={t("filterMenu.searchLabel", {label: model.fieldName})}
      placeholder={t("filterMenu.searchPlaceholder")} onChange={event => setSearch(event.target.value)} />
    <label className="flex items-center gap-2"><input type="checkbox" checked={all} ref={node => {if (node) node.indeterminate = some && !all;}}
      disabled={!model.allCommand} onChange={event => void onCommand(event.target.checked ? model!.allCommand : model!.noneCommand)} />{t("filterMenu.selectAllCheckbox")}</label>
    <div className="flex max-h-48 flex-col gap-1 overflow-y-auto">
      {model.members.filter(member => (member.label ?? t("pivotTable.baseItem.blank")).toLocaleLowerCase().includes(search.toLocaleLowerCase())).map(member =>
        <label key={member.key} className="flex items-center gap-2"><input type="checkbox" aria-label={member.label ?? t("pivotTable.baseItem.blank")} checked={member.selected} disabled={!member.command}
          onChange={() => void onCommand(member.command)} /><span className="min-w-0 flex-1 break-words">{member.label ?? t("pivotTable.baseItem.blank")}</span>
          <span className="text-gray-500">{member.count}</span></label>)}
    </div>
  </div>;
}
