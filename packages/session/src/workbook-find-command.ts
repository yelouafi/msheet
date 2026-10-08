import type { WorkbookFindMatch } from "@msheet/workbook-runtime";
import type { WorkbookSession } from "./workbook-session";
import type { WorkbookSessionFindOptions, WorkbookSessionReplaceOptions, WorkbookFindAllResult, WorkbookFindNextResult, WorkbookReplaceResult, WorkbookReplaceAllResult } from "./workbook-find";
export type WorkbookFindCommand =
  | {readonly kind: "findAll"; readonly options: WorkbookSessionFindOptions}
  | {readonly kind: "findNext"; readonly options: WorkbookSessionFindOptions}
  | {readonly kind: "replaceAll"; readonly options: WorkbookSessionReplaceOptions}
  | {readonly kind: "replaceNext"; readonly options: WorkbookSessionReplaceOptions}
  | {readonly kind: "replaceMatch"; readonly match: WorkbookFindMatch; readonly options: WorkbookSessionReplaceOptions}
  | {readonly kind: "selectFindMatch"; readonly match: WorkbookFindMatch};
export type WorkbookFindCommandResult<T extends WorkbookFindCommand> = T extends {kind: "findAll"} ? WorkbookFindAllResult
  : T extends {kind: "findNext"} ? WorkbookFindNextResult : T extends {kind: "replaceAll"} ? WorkbookReplaceAllResult
  : T extends {kind: "selectFindMatch"} ? boolean : (WorkbookReplaceResult & {readonly nextMatch?: WorkbookFindMatch});

export async function executeWorkbookFindCommand<T extends WorkbookFindCommand>(session: WorkbookSession, command: T): Promise<WorkbookFindCommandResult<T>> {
  const clipboard = session.snapshot().clipboard, shouldDismissOutline = command.kind !== "findAll";
  const result = command.kind === "findAll" ? session.findAll(command.options)
    : command.kind === "findNext" ? session.findNext(command.options)
    : command.kind === "replaceAll" ? await session.replaceAll(command.options)
    : command.kind === "replaceNext" ? await session.replaceAndFindNext(command.options)
    : command.kind === "replaceMatch" ? await session.replaceAndFindNext(command.options, command.match)
    : session.selectFindMatch(command.match);
  const succeeded = typeof result === "boolean" ? result : result.ok;
  if (shouldDismissOutline && succeeded && session.snapshot().clipboard === clipboard)
    session.dismissClipboardOverlay();
  return result as WorkbookFindCommandResult<T>;
}
