import { ownData } from "@msheet/core/owned-data";
import type { WorkbookSpecialCellKind, WorkbookSpecialCellOptions } from "@msheet/workbook-runtime";
import type { WorkbookSession } from "./workbook-session";
import type { WorkbookReferenceInputResult } from "./workbook-reference-input";

export type WorkbookGoToSpecialKind = WorkbookSpecialCellKind | "currentRegion" | "lastCell" | "visibleCellsOnly";
export type WorkbookGoToCommand = {readonly kind: "goTo"; readonly target: string}
  | {readonly kind: "goToSpecial"; readonly specialKind: WorkbookGoToSpecialKind; readonly options?: WorkbookSpecialCellOptions};
export type WorkbookGoToErrorCode = Extract<WorkbookReferenceInputResult, {ok: false}>["code"]
  | "noCurrentRegion" | "noUsedCell" | "noMatchingCells";
export type WorkbookGoToCommandResult = {readonly ok: true} | {readonly ok: false; readonly code: WorkbookGoToErrorCode};

/** Navigation has no workbook commit outcome. UI consumers need only success or
 * a semantic error; selected geometry remains available in the session snapshot. */
export function executeWorkbookGoToCommand(session: WorkbookSession, command: WorkbookGoToCommand): WorkbookGoToCommandResult {
  const result = command.kind === "goTo" ? session.goTo(command.target)
    : command.specialKind === "currentRegion" ? session.selectCurrentRegion()
    : command.specialKind === "lastCell" ? session.goToLastCell()
    : command.specialKind === "visibleCellsOnly" ? session.selectVisibleCells()
    : session.selectCellsByKind(command.specialKind, command.options);
  return ownData(result.ok ? {ok: true as const} : {ok: false as const, code: result.code});
}
