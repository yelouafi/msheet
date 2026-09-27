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
export function executeWorkbookGoToCommand(session: WorkbookSession, input: unknown): WorkbookGoToCommandResult {
  let command: unknown;
  try {command = ownData(input);} catch {return ownData({ok: false, code: "invalidReference"});}
  if (!isGoToCommand(command)) return ownData({ok: false, code: "invalidReference"});
  const clipboard = session.snapshot().clipboard;
  const result = command.kind === "goTo" ? session.goTo(command.target)
    : command.specialKind === "currentRegion" ? session.selectCurrentRegion()
    : command.specialKind === "lastCell" ? session.goToLastCell()
    : command.specialKind === "visibleCellsOnly" ? session.selectVisibleCells()
    : session.selectCellsByKind(command.specialKind, command.options);
  if (result.ok && session.snapshot().clipboard === clipboard) session.dismissClipboardOverlay();
  return ownData(result.ok ? {ok: true as const} : {ok: false as const, code: result.code});
}


function isGoToCommand(value: unknown): value is WorkbookGoToCommand {
  if (!value || typeof value !== "object" || Array.isArray(value) || !("kind" in value)) return false;
  if (value.kind === "goTo") return "target" in value && typeof value.target === "string";
  if (value.kind !== "goToSpecial" || !("specialKind" in value) || typeof value.specialKind !== "string"
    || !["currentRegion", "lastCell", "visibleCellsOnly", "blanks", "constants", "dataValidation", "formulas", "errors"].includes(value.specialKind)) return false;
  if (!("options" in value) || value.options === undefined) return true;
  const options = value.options;
  if (!options || typeof options !== "object" || Array.isArray(options)) return false;
  if (!("valueTypes" in options) || options.valueTypes === undefined) return true;
  if (!Array.isArray(options.valueTypes)) return false;
  for (const kind of options.valueTypes) if (!["errors", "logicals", "numbers", "text"].includes(kind)) return false;
  return true;
}
