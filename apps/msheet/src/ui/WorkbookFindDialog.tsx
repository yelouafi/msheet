import {executeWorkbookFindCommand, type WorkbookSession} from "./spreadsheet-ui-session";
import {FindDialogContent, type FindDialogProps} from "./FindDialogView";

export function WorkbookFindDialog({session, returnFocusToGrid, ...props}: FindDialogProps & {
  session: WorkbookSession; returnFocusToGrid: () => void;
}) {
  return <FindDialogContent {...props} returnFocusToGrid={returnFocusToGrid}
    model={{actions: {dispatchCommand: command => executeWorkbookFindCommand(session, command)}}} />;
}
