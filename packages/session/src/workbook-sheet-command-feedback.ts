import type {Immutable} from "@msheet/core/owned-data";
import type {WorkbookCommand, WorkbookCommit} from "@msheet/workbook-runtime";

export interface WorkbookSheetCommandFeedbackReadModel {
  readonly id: number;
  readonly kind: "added" | "copied" | "deleted" | "hidden" | "moved" | "renamed" | "color-set" | "color-cleared" | "unhidden";
  readonly name: string;
}

const feedbackKinds: Partial<Record<WorkbookCommand["kind"], WorkbookSheetCommandFeedbackReadModel["kind"]>> = {
  "sheet.create": "added", "sheet.duplicate": "copied", "sheet.delete": "deleted", "sheet.moveBefore": "moved",
  "sheet.rename": "renamed", "sheet.setVisibility": "hidden", "sheet.setTabColor": "color-set",
};

/** Describes the published command, using its exact before/after snapshots. */
export function getWorkbookSheetCommandFeedback(command: Immutable<WorkbookCommand>, commit: WorkbookCommit, id: number): WorkbookSheetCommandFeedbackReadModel | null {
  let kind = feedbackKinds[command.kind];
  if (!kind) return null;
  if (command.kind === "sheet.create") {
    const previous = new Set(commit.before.sheets.map(sheet => sheet.id));
    const created = commit.after.sheets.find(sheet => !previous.has(sheet.id));
    return created ? Object.freeze({id, kind, name: created.name}) : null;
  }
  if (!("sheetId" in command)) return null;
  const after = commit.after.sheets.find(sheet => sheet.id === command.sheetId);
  const name = after?.name ?? commit.before.sheets.find(sheet => sheet.id === command.sheetId)?.name;
  if (!name) return null;
  if (command.kind === "sheet.setVisibility") kind = after?.visibility === "hidden" ? "hidden" : "unhidden";
  if (command.kind === "sheet.setTabColor") kind = commit.after.sheet(command.sheetId).tabColor ? "color-set" : "color-cleared";
  return Object.freeze({id, kind, name});
}
