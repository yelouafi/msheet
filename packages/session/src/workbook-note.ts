import {coordToLabel} from "@msheet/core/cell-address";
import {resolveMergeAnchor} from "@msheet/core/merges";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export interface WorkbookNoteDraft {readonly author: string; readonly text: string}
export interface WorkbookNoteCommand {
  readonly kind: "session.editNote";
  readonly sheetId: string; readonly row: number; readonly col: number;
  readonly expectedRevision: number;
  /** Null deletes only the ordinary note. Threaded comments are separate. */
  readonly draft: WorkbookNoteDraft | null;
}
export function getWorkbookNoteReadModel(snapshot: WorkbookSessionSnapshot, input?: WorkbookNoteDraft) {
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, sheet = workbook.sheet(sheetId);
  const cell = resolveMergeAnchor(sheet, snapshot.selection.activeCell), stored = workbook.cell(sheetId,cell), note = stored?.note;
  const reason = snapshot.editing ? "editing"
    : sheet.protection && !sheet.protection.permissions.editObjects ? "protected"
    : !note && stored?.commentThread ? "threaded" : null;
  const enabled = !reason && snapshot.pendingCommandCount === 0;
  const draft = input ?? note ?? {author:"msheet",text:""};
  const valid = typeof draft?.text === "string" && typeof draft?.author === "string" && (!!note || draft.author.trim().length > 0);
  const base = {kind:"session.editNote" as const,sheetId,...cell,expectedRevision:workbook.revision};
  const removeCommand = note && enabled ? {...base,draft:null} : null;
  const options: {id:"note.view"|"note.edit"|"note.delete"|"note.add";enabled:boolean;command:WorkbookNoteCommand|null;
    unavailableReason?:"editing"|"protected"|"threaded"|null;effect?:{kind:"openNoteDialog";mode:"view"|"edit"}}[] = note ? [
    {id:"note.view",enabled:!snapshot.editing,command:null,effect:{kind:"openNoteDialog" as const,mode:"view" as const}},
    {id:"note.edit",enabled,command:null,effect:{kind:"openNoteDialog" as const,mode:"edit" as const}},
    {id:"note.delete",enabled:!!removeCommand,command:removeCommand},
  ] : [{id:"note.add",enabled,command:null,unavailableReason:reason,effect:{kind:"openNoteDialog" as const,mode:"edit" as const}}];
  return ownData({target:{sheetId,...cell,label:coordToLabel(cell)},note:note ?? null,draft,
    reason,editEnabled:enabled,invalidAuthor:!valid,command:enabled && valid ? {...base,draft} : null,removeCommand,options});
}
/** Guard the captured dialog target inside the existing session submission queue. */
export function prepareWorkbookNote(snapshot: WorkbookSessionSnapshot, command: WorkbookNoteCommand) {
  const reject = (code:string,message:string) => ({status:"rejected" as const,code,message});
  if (command.expectedRevision !== snapshot.workbook.revision) return reject("staleRevision","The workbook changed. Close and reopen the note before saving.");
  const model = getWorkbookNoteReadModel(snapshot);
  if (command.sheetId !== model.target.sheetId || command.row !== model.target.row || command.col !== model.target.col)
    return reject("notActiveCell","The note's selected cell changed. Close and reopen the note.");
  if (model.reason) return reject(model.reason,model.reason === "threaded" ? "This cell has a threaded comment; note authoring is unavailable."
    : model.reason === "protected" ? "Worksheet protection does not permit changing notes." : "Finish editing the cell before changing its note.");
  if (command.draft !== null && (typeof command.draft?.text !== "string" || typeof command.draft?.author !== "string"
    || !model.note && !command.draft.author.trim())) return reject("invalidNote","Enter a note author before saving.");
  const note = command.draft === null ? null : {author:model.note?.author ?? command.draft.author,text:command.draft.text};
  return {status:"prepared" as const,command:{kind:"cells.annotate" as const,sheetId:command.sheetId,writes:[{row:command.row,col:command.col,note}]}};
}
