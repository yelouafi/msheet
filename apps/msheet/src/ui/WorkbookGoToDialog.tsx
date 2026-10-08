import {useSyncExternalStore} from "react";
import {executeWorkbookGoToCommand, getWorkbookGoToReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {GoToDialogContent, type GoToDialogProps} from "./GoToDialogView";
export function WorkbookGoToDialog({session, returnFocusToGrid, ...props}: GoToDialogProps & {
  session: WorkbookSession; returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  return <GoToDialogContent {...props} returnFocusToGrid={returnFocusToGrid}
    model={{viewModel: getWorkbookGoToReadModel(snapshot), actions: {dispatchCommand: command => executeWorkbookGoToCommand(session, command)}}} />;
}
