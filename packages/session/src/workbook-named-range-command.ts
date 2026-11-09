import {getNamedRangeScope, getNamedRangeStorageKey, isValidNamedRangeName, normalizeNamedRangeKey} from "@msheet/core/named-ranges";
import type {SingleWorkbookCommand} from "@msheet/workbook-runtime";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {NamedRangeCommand} from "./named-range-types";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {parseWorkbookReferenceInput, resolveWorkbookReferenceArea} from "./workbook-reference-input";
import {formatWorkbookNamedRangeReference} from "./workbook-named-range-reference";

import {formatWorkbookReferenceLabel} from "./workbook-reference-pick";

type NameMutation = Extract<SingleWorkbookCommand, {kind: `name.${string}` | "table.rename"}>;

export type WorkbookNamedRangeCommandResult = {readonly ok: true; readonly id?: string; readonly revision?: number}
  | {readonly ok: false; readonly code: string};

/** Resolve UI drafts against one captured version. The session admits this
 * preparation with that revision, preventing queued edits from overwriting it. */
export function prepareWorkbookNamedRangeCommand(snapshot: WorkbookSessionSnapshot, command: Immutable<NamedRangeCommand>) {
  const reject = (code: string) => ({ok: false as const, code});
  const {workbook} = snapshot;
  if (snapshot.editing) return reject("editingUnavailable");
  const mutation = (commands: readonly NameMutation[], id?: string) => ownData({ok: true as const,
    kind: "mutation" as const, command: {kind: "workbook.batch" as const, commands}, ...(id ? {id} : {})});
  const read = (id: string) => Object.hasOwn(workbook.namedRanges, id) ? workbook.namedRanges[id] : undefined;
  if (command.kind === "deleteNamedRange" || command.kind === "deleteNamedRanges") {
    const ids = [...new Set(command.kind === "deleteNamedRange" ? [command.id] : command.ids)];
    if (!ids.length) return reject("notFound");
    const names = ids.map(read);
    if (names.some(name => !name)) return reject("notFound");
    if (names.some(name => name?.source)) return reject("generatedRange");
    return mutation(names.map(name => ({kind: "name.remove", name: name!.name, scope: getNamedRangeScope(name!)})));
  }
  if (command.kind === "navigateToNamedRange") {
    if (command.id.startsWith("table:")) {
      const table = workbook.tables[command.id.slice(6)];
      if (!table) return reject("notFound");
      return ownData({ok: true as const, kind: "navigate" as const, sheetId: table.sheetId, range: table.range, id: command.id});
    }
    const name = read(command.id);
    if (!name || name.refersTo || name.referenceError || !workbook.sheets.some(sheet => sheet.id === name.sheetId)) return reject("notFound");
    return ownData({ok: true as const, kind: "navigate" as const, sheetId: name.sheetId, range: {start: name.start, end: name.end}, id: command.id});
  }
  const name = command.name.trim();
  if (!name) return reject("emptyName");
  if (!isValidNamedRangeName(name)) return reject("invalidName");
  if (command.kind === "renameTableName") {
    const tableId = command.id.startsWith("table:") ? command.id.slice(6) : "";
    if (!Object.hasOwn(workbook.tables, tableId)) return reject("notFound");
    return mutation([{kind: "table.rename", tableId, name}], command.id);
  }
  const scope = command.scope, comment = command.comment ?? "", reference = command.reference.trim();
  if (comment.length > 255) return reject("commentTooLong");
  if (scope.kind === "worksheet" && !workbook.sheets.some(sheet => sheet.id === scope.sheetId)) return reject("unknownSheet");
  const current = command.kind === "updateNamedRange" ? read(command.id) : undefined;
  if (command.kind === "updateNamedRange" && !current) return reject("notFound");
  if (current?.source) return reject("generatedRange");
  if (current && getNamedRangeStorageKey(current.name, getNamedRangeScope(current)) !== getNamedRangeStorageKey(current.name, scope))
    return reject("scopeChangeNotAllowed");
  const id = getNamedRangeStorageKey(name, scope);
  if (read(id) && (command.kind !== "updateNamedRange" || command.id !== id)) return reject("duplicateName");
  if (Object.values(workbook.tables).some(table => normalizeNamedRangeKey(table.name) === normalizeNamedRangeKey(name))) return reject("tableNameConflict");
  if (!reference) return reject("emptyReference");
  const commands: NameMutation[] = [];
  if (current && current.name !== name) commands.push({kind: "name.rename", name: current.name, newName: name, scope});
  const target = current ? workbook.sheets.find(sheet => sheet.id === current.sheetId) : undefined;
  const currentReference = current?.refersTo ?? (current?.referenceError ? `=${current.referenceError}`
    : current && target ? formatWorkbookNamedRangeReference(target.name, current.start, current.end) : undefined);
  if (current && reference === currentReference) {
    if (comment !== (current.comment ?? "")) commands.push({kind: "name.setComment", name, scope, comment});
    return mutation(commands, id);
  }
  const expression = reference.replace(/^=/, "").trim();
  const parsedReference = parseWorkbookReferenceInput(workbook, snapshot.activeSheetId, reference);
  const resolved = parsedReference.ok ? resolveWorkbookReferenceArea(workbook, parsedReference.sheetId, parsedReference.range) : parsedReference;
  const absolute = /^\$[A-Z]+\$\d+(?::\$[A-Z]+\$\d+)?$/i.test(expression.slice(expression.lastIndexOf("!") + 1));
  const address = expression.slice(expression.lastIndexOf("!") + 1);
  const absoluteAxis = /^\$[A-Z]+:\$[A-Z]+$/i.test(address) || /^\$\d+:\$\d+$/.test(address);
  const whole = parsedReference.ok && parsedReference.whole;
  if (!whole && (!reference.startsWith("=") || absolute)) {
    if (!resolved.ok) return reject(resolved.code === "unknownSheet" ? "unknownSheet" : "invalidReference");
    commands.push({kind: "name.setRange", name, scope, comment, sheetId: resolved.sheetId, start: resolved.range.start, end: resolved.range.end});
  } else {
    let formula = reference.startsWith("=") ? reference : `=${reference}`;
    if (parsedReference.ok && whole) {
      const targetSheet = workbook.sheets.find(sheet => sheet.id === parsedReference.sheetId)!;
      formula = !reference.startsWith("=") || absolute || absoluteAxis
        ? formatWorkbookReferenceLabel(workbook, {mode: "range", style: "absolute", ownerSheetId: targetSheet.id,
          sheetId: targetSheet.id, ...parsedReference.range, whole})
        : `='${targetSheet.name.replace(/'/g, "''")}'!${address}`;
    }
    const parsed = workbook.conditionalFormatFormulaInput(formula, "draft");
    if (parsed.canonical === null) return reject("invalidReference");
    commands.push({kind: "name.setFormula", name, scope, comment, refersTo: parsed.canonical,
      sheetId: current?.refersTo ? current.sheetId : snapshot.activeSheetId,
      baseCell: current?.refersTo ? current.baseCell ?? current.start : snapshot.selection.activeCell});
  }
  return mutation(commands, id);
}
