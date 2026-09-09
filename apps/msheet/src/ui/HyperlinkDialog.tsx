import type {SpreadsheetHyperlinkCommand} from "./spreadsheet-ui-session";
import {useState} from "react";
import {useUiStrings} from "./ui-i18n";
import {HyperlinkDialogView} from "./HyperlinkDialogView";
import {useGridFocusReturn} from "./use-grid-focus-return";
import {getInitialHyperlinkDialogDraft, useHyperlinkDialogModel} from "./use-hyperlink-dialog-model";
export function HyperlinkDialog({onClose}: {onClose(): void}) {
  const {displayLanguage} = useUiStrings();
  const [draft, setDraft] = useState(getInitialHyperlinkDialogDraft);
  const {dispatch, viewModel} = useHyperlinkDialogModel(draft);
  return <HyperlinkDialogView<SpreadsheetHyperlinkCommand> displayLanguage={displayLanguage} onClose={onClose} returnFocusToGrid={useGridFocusReturn()} draft={draft} setDraft={setDraft} model={viewModel} dispatch={dispatch} />;
}
