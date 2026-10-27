import {useMemo, useState, useSyncExternalStore} from "react";
import {getWorkbookNamedRangeManagerReadModel, getWorkbookNamedRangeSelectionReference, type WorkbookSession, type WorkbookSessionSnapshot} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {NamedRangePanelView, type NamedRangeListViewState} from "./NamedRangePanelView";

/** The selection when "Named range manager…" ran, captured by the workspace before this module loads. */
export interface NamedRangeCapture {readonly sheetId: string; readonly selection: WorkbookSessionSnapshot["selection"]}

/** The named-range manager inspector panel; the list's filter and sort are view state answered by the session read model. */
export function WorkbookNamedRangePanel({session, capture, displayLanguage, onClose, onCancel, onCollapse, onNotice, returnFocusToGrid}: {
  session: WorkbookSession; capture?: NamedRangeCapture; displayLanguage?: DisplayLanguageSetting;
  onClose(): void; onCancel(): void; onCollapse(): void; onNotice(text: string): void; returnFocusToGrid(): void;
}) {
  const [listView, setListView] = useState<NamedRangeListViewState>({filter: "all", sort: "name", descending: false});
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const viewModel = useMemo(() => getWorkbookNamedRangeManagerReadModel(snapshot, listView), [snapshot, listView]);
  const [initialReference] = useState(() => capture
    ? getWorkbookNamedRangeSelectionReference(snapshot, capture.sheetId, capture.selection) : viewModel.selectionReference);
  const actions = useMemo(() => ({dispatchCommand: session.dispatchNamedRangeCommand,
    currentRevision: () => session.snapshot().workbook.revision}), [session]);
  return <NamedRangePanelView displayLanguage={displayLanguage} viewModel={viewModel} listView={listView} onListViewChange={setListView}
    initialReference={initialReference} picker={session} actions={actions}
    onClose={onClose} onCancel={onCancel} onCollapse={onCollapse} onNotice={onNotice} returnFocusToGrid={returnFocusToGrid} />;
}
