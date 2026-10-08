import { canonicalizeFormulaInput, getFormulaExpression, parse, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { tokenize } from "@msheet/formula/tokenizer";
import type { CellCoord, NamedRangeScope } from "@msheet/core/types";
import type { AuthoredName as NamedRange } from "../model/workbook";
import { CURRENT_WORKBOOK_NAME_QUALIFIER, createNamedRange, getNamedRangeStorageKey, isValidNamedRangeName, normalizeNamedRangeKey } from "@msheet/core/named-ranges";
import type { SingleWorkbookCommand } from "../commands";
import type { CommandRejection } from "../command-rejection";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";

type NameCommand = Exclude<Extract<SingleWorkbookCommand, { kind: `name.${string}` }>, {kind: "name.setPivotResult" | "name.rename"}>;
export function prepareName(
  names: Readonly<Record<string, Immutable<NamedRange>>>,
  sheets: Readonly<Record<string, {readonly gridRows: number; readonly gridCols: number}>>,
  tableNames: readonly string[],
  command: Immutable<NameCommand>,
  registry: FormulaFunctionRegistryReadView,
): { status: "prepared"; names: Readonly<Record<string, Immutable<NamedRange>>> } | CommandRejection {
  const invalid = (message: string): CommandRejection => ({ status: "rejected", code: "invalidName", message });
  if (typeof command.name !== "string" || !isValidNamedRangeName(command.name)) return invalid("Invalid defined name.");
  const scope = command.scope ?? { kind: "workbook" };
  if (scope.kind !== "workbook" && (scope.kind !== "worksheet" || !Object.hasOwn(sheets, scope.sheetId))) return invalid("Invalid name scope.");
  const key = getNamedRangeStorageKey(command.name, scope);
  if (command.kind === "name.remove") {
    if (!Object.hasOwn(names, key)) return { status: "prepared", names };
    const { [key]: _removed, ...remaining } = names;
    return { status: "prepared", names: ownData(remaining) };
  }
  if (command.kind === "name.setComment") {
    if (typeof command.comment !== "string" || command.comment.length > 255) return invalid("Invalid name comment.");
    if (!Object.hasOwn(names, key)) return invalid("The defined name does not exist.");
    const previous = names[key];
    if ((previous.comment ?? "") === command.comment) return {status: "prepared", names};
    const {comment: _comment, ...definition} = previous;
    return {status: "prepared", names: ownData({...names, [key]: {...definition, ...(command.comment ? {comment: command.comment} : {})}})};
  }
  if (!Object.hasOwn(sheets, command.sheetId)) return invalid("Name target worksheet does not exist.");
  const sheet = sheets[command.sheetId];
  const validCoord = (coord: Immutable<CellCoord>) => coord && Number.isSafeInteger(coord.row) && coord.row >= 0
    && coord.row < sheet.gridRows && Number.isSafeInteger(coord.col) && coord.col >= 0 && coord.col < sheet.gridCols;
  const start = command.kind === "name.setFormula" ? command.baseCell : command.start;
  const end = command.kind === "name.setFormula" ? command.baseCell : command.end;
  if (!validCoord(start) || (end !== undefined && !validCoord(end))) return invalid("Invalid named range coordinates.");
  if (command.comment !== undefined && (typeof command.comment !== "string" || command.comment.length > 255)) return invalid("Invalid name comment.");
  if (tableNames.some(name => normalizeNamedRangeKey(name) === normalizeNamedRangeKey(command.name))) return invalid("Name conflicts with a table.");
  const definition: NamedRange = createNamedRange(command.name, { sheetId: command.sheetId, start, end, scope, comment: command.comment });
  if (command.kind === "name.setFormula") {
    if (typeof command.refersTo !== "string") return invalid("Expected a defined-name formula.");
    const formula = canonicalizeFormulaInput(command.refersTo, { functionRegistry: registry });
    const expression = getFormulaExpression(formula);
    if (expression === null) return invalid("Expected a defined-name formula.");
    try { parse(tokenize(expression, {decimalSeparator: "."}), { functionRegistry: registry }); }
    catch { return invalid("Invalid defined-name formula syntax."); }
    definition.refersTo = formula;
    definition.baseCell = { ...command.baseCell };
    const previous = Object.hasOwn(names, key) ? names[key] : undefined;
    // Metadata edits and idempotent submissions must not replace historical
    // caller semantics with a fresh relative template. An explicit formula,
    // base, or authoring-sheet change deliberately authors a new definition.
    if (previous?.formulaBindings && !previous.referenceError && !previous.source
      && previous.refersTo === formula && previous.sheetId === definition.sheetId
      && equalData(previous.baseCell ?? previous.start, definition.baseCell)) {
      definition.formulaBindings = previous.formulaBindings;
      definition.start = previous.start;
      definition.end = previous.end;
    }
  }
  if (Object.hasOwn(names, key) && equalData(names[key], definition)) return { status: "prepared", names };
  return { status: "prepared", names: ownData({ ...names, [key]: definition }) };
}

export function resolveStoredName(
  names: Readonly<Record<string, Immutable<NamedRange>>>, name: string,
  currentSheetId: string, qualifier: string | undefined,
  sheetIdForName: (name: string) => string | undefined, workbookName: string | null,
  scope?: Immutable<NamedRangeScope>,
): Immutable<NamedRange> | undefined {
  const read = (scope: NamedRangeScope) => {
    const key = getNamedRangeStorageKey(name, scope);
    return Object.hasOwn(names, key) ? names[key] : undefined;
  };
  if (scope !== undefined) return read(scope);
  if (qualifier !== undefined) {
    if (qualifier === CURRENT_WORKBOOK_NAME_QUALIFIER) return read({kind: "workbook"});
    const sheetId = sheetIdForName(qualifier);
    if (sheetId) return read({ kind: "worksheet", sheetId });
    return workbookName && normalizeNamedRangeKey(workbookName) === normalizeNamedRangeKey(qualifier)
      ? read({ kind: "workbook" }) : undefined;
  }
  return read({ kind: "worksheet", sheetId: currentSheetId }) ?? read({ kind: "workbook" });
}
