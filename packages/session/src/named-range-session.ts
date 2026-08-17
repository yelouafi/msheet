import { normalizeBounds } from "@msheet/core/bounds";
import { colToLetter } from "@msheet/core/cell-address";
import { SpreadsheetError } from "@msheet/core/errors";
import { formatCellDisplayValue } from "@msheet/formula/display-format";
import {
  getNamedRangeScope,
  getNamedRangeStorageKey,
  isValidNamedRangeName,
  normalizeNamedRangeKey,
} from "@msheet/core/named-ranges";
import { isValidSpreadsheetTableName } from "@msheet/core/tables";
import type {
  CellCoord,
  NamedRangeScope,
  SelectionState,
} from "@msheet/core/types";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/tokenizer";
import type { ASTNode } from "@msheet/formula/ast";
import {
  canonicalizeFormulaInput,
  getFormulaExpression,
} from "@msheet/formula-language";
import type { SessionKernel } from "./session-kernel";

export type SpreadsheetNamedRangeErrorCode =
  | "duplicateName"
  | "commentTooLong"
  | "emptyName"
  | "emptyReference"
  | "generatedRange"
  | "invalidName"
  | "invalidReference"
  | "notFound"
  | "scopeChangeNotAllowed"
  | "tableNameConflict"
  | "unknownSheet";

export type SpreadsheetNamedRangeCommand =
  | {
      kind: "createNamedRange";
      name: string;
      reference: string;
      scope: NamedRangeScope;
      comment?: string;
    }
  | {
      id: string;
      kind: "updateNamedRange";
      name: string;
      reference: string;
      scope: NamedRangeScope;
      comment?: string;
    }
  | {
      id: string;
      kind: "deleteNamedRange";
    }
  | {
      ids: string[];
      kind: "deleteNamedRanges";
    }
  | {
      id: string;
      kind: "navigateToNamedRange";
    }
  | {
      id: string;
      kind: "renameTableName";
      name: string;
    };

export type SpreadsheetNamedRangeCommandResult =
  | { ok: true; id?: string }
  | { ok: false; code: SpreadsheetNamedRangeErrorCode };

export interface SpreadsheetNamedRangeItemReadModel {
  editable: boolean;
  definitionEditable: boolean;
  removable: boolean;
  kind: "definedName" | "tableName";
  managedBy?: "pivot" | "table";
  id: string;
  name: string;
  reference: string;
  scope: NamedRangeScope;
  scopeSheetName?: string;
  targetSheetId?: string;
  targetSheetName?: string;
  hasReferenceError: boolean;
  navigable: boolean;
  comment: string;
  value: string;
  hasError: boolean;
}

export interface SpreadsheetNamedRangeSheetReadModel {
  id: string;
  name: string;
}

export interface SpreadsheetNamedRangeManagerReadModel {
  activeSheetId: string;
  items: SpreadsheetNamedRangeItemReadModel[];
  selectionReference: string;
  sheets: SpreadsheetNamedRangeSheetReadModel[];
}

interface NamedRangeSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

type NamedRangeSessionStatePatch = Partial<NamedRangeSessionState>;

export interface NamedRangeSessionContext
  extends SessionKernel<NamedRangeSessionState, NamedRangeSessionStatePatch> {
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId?: string): SelectionState;
  setSelectionFocus(coord: CellCoord, sheetId?: string): CellCoord;
}

export interface SpreadsheetNamedRangeSessionApi {
  createCommand(
    input: Omit<Extract<SpreadsheetNamedRangeCommand, { kind: "createNamedRange" }>, "kind">,
  ): SpreadsheetNamedRangeCommand;
  createUpdateCommand(
    input: Omit<Extract<SpreadsheetNamedRangeCommand, { kind: "updateNamedRange" }>, "kind">,
  ): SpreadsheetNamedRangeCommand;
  dispatch(command: unknown): SpreadsheetNamedRangeCommandResult;
  execute(command: SpreadsheetNamedRangeCommand): SpreadsheetNamedRangeCommandResult;
  getReadModel(): SpreadsheetNamedRangeManagerReadModel;
}

function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function absoluteCellLabel(coord: CellCoord): string {
  return `$${colToLetter(coord.col)}$${coord.row + 1}`;
}

function formatAbsoluteReference(
  sheetName: string,
  start: CellCoord,
  end: CellCoord,
): string {
  const startLabel = absoluteCellLabel(start);
  const endLabel = absoluteCellLabel(end);
  return `=${quoteSheetName(sheetName)}!${startLabel}${startLabel === endLabel ? "" : `:${endLabel}`}`;
}

function isNamedRangeCommand(command: unknown): command is SpreadsheetNamedRangeCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) return false;
  const candidate = command as Record<string, unknown>;
  switch (candidate.kind) {
    case "createNamedRange":
      return typeof candidate.name === "string"
        && typeof candidate.reference === "string"
        && isNamedRangeScope(candidate.scope)
        && (candidate.comment === undefined || typeof candidate.comment === "string");
    case "updateNamedRange":
      return typeof candidate.id === "string"
        && typeof candidate.name === "string"
        && typeof candidate.reference === "string"
        && isNamedRangeScope(candidate.scope)
        && (candidate.comment === undefined || typeof candidate.comment === "string");
    case "deleteNamedRange":
    case "navigateToNamedRange":
      return typeof candidate.id === "string";
    case "renameTableName":
      return typeof candidate.id === "string" && typeof candidate.name === "string";
    case "deleteNamedRanges":
      return Array.isArray(candidate.ids)
        && candidate.ids.length > 0
        && candidate.ids.every((id) => typeof id === "string");
    default:
      return false;
  }
}

function isNamedRangeScope(value: unknown): value is NamedRangeScope {
  if (!value || typeof value !== "object" || !("kind" in value)) return false;
  const candidate = value as Record<string, unknown>;
  return candidate.kind === "workbook"
    || (candidate.kind === "worksheet" && typeof candidate.sheetId === "string");
}

export class NamedRangeSessionFacet implements SpreadsheetNamedRangeSessionApi {
  constructor(private readonly context: NamedRangeSessionContext) {}

  createCommand(
    input: Omit<Extract<SpreadsheetNamedRangeCommand, { kind: "createNamedRange" }>, "kind">,
  ): SpreadsheetNamedRangeCommand {
    return { kind: "createNamedRange", ...input };
  }

  createUpdateCommand(
    input: Omit<Extract<SpreadsheetNamedRangeCommand, { kind: "updateNamedRange" }>, "kind">,
  ): SpreadsheetNamedRangeCommand {
    return { kind: "updateNamedRange", ...input };
  }

  getReadModel(): SpreadsheetNamedRangeManagerReadModel {
    const state = this.context.getState();
    const document = this.context.engine.getState();
    const sheets = document.sheetOrder.flatMap((id) => {
      const sheet = document.sheets[id];
      return sheet ? [{ id, name: sheet.name }] : [];
    });
    const items: SpreadsheetNamedRangeItemReadModel[] = Object.entries(
      document.namedRanges,
    ).flatMap(([id, namedRange]): SpreadsheetNamedRangeItemReadModel[] => {
      const targetSheet = document.sheets[namedRange.sheetId];
      if (!targetSheet && !namedRange.referenceError) return [];
      const scope = getNamedRangeScope(namedRange);
      const scopeSheetName = scope.kind === "worksheet"
        ? document.sheets[scope.sheetId]?.name
        : undefined;
      const evaluatedValue = this.context.engine.evaluateDefinedNameValue(
        id,
        state.activeSheetId,
        state.selection.activeCell,
      );
      let collectionValue = false;
      if (namedRange.refersTo) {
        const expression = getFormulaExpression(namedRange.refersTo);
        if (expression !== null) {
          try {
            const definitionAst = parse(tokenize(expression), {
              functionRegistry: this.context.engine.getFormulaFunctionRegistry(),
            });
            collectionValue = definitionAst.type === "union"
              || definitionAst.type === "arrayConstant"
              || (definitionAst.type === "functionCall" && definitionAst.functionId === "lambda");
          } catch {
            // The validation path prevents this for newly created definitions.
          }
        }
      }
      const value = collectionValue
        ? "{...}"
        : formatCellDisplayValue(
            { input: "", value: evaluatedValue ?? null },
            this.context.engine.getLocale(),
            this.context.engine.getDateOrderPreference(),
            this.context.engine.getSettings().decimalSeparator,
            this.context.engine.getSettings().thousandsSeparator,
            this.context.engine.getFunctionLanguage(),
          );
      return [{
        editable: !namedRange.source,
        definitionEditable: !namedRange.source,
        removable: !namedRange.source,
        kind: "definedName" as const,
        ...(namedRange.source ? { managedBy: "pivot" as const } : {}),
        id,
        name: namedRange.name,
        reference: namedRange.refersTo ?? (namedRange.referenceError
          ? `=${namedRange.referenceError}`
          : formatAbsoluteReference(
              targetSheet!.name,
              namedRange.start,
              namedRange.end,
            )),
        scope,
        hasReferenceError: Boolean(namedRange.referenceError),
        navigable: !namedRange.refersTo && !namedRange.referenceError,
        comment: namedRange.comment ?? "",
        value,
        hasError: Boolean(namedRange.referenceError)
          || evaluatedValue instanceof SpreadsheetError,
        ...(scopeSheetName ? { scopeSheetName } : {}),
        ...(targetSheet
          ? {
              targetSheetId: targetSheet.id,
              targetSheetName: targetSheet.name,
            }
          : {}),
      }];
    });
    for (const table of Object.values(document.tables)) {
      const targetSheet = document.sheets[table.sheetId];
      if (!targetSheet) continue;
      const bounds = normalizeBounds(table.range);
      items.push({
        editable: true,
        definitionEditable: false,
        removable: false,
        kind: "tableName",
        managedBy: "table",
        id: `table:${table.id}`,
        name: table.name,
        reference: formatAbsoluteReference(
          targetSheet.name,
          bounds.topLeft,
          bounds.bottomRight,
        ),
        scope: { kind: "workbook" },
        hasReferenceError: false,
        navigable: true,
        comment: "",
        value: "{...}",
        hasError: false,
        targetSheetId: targetSheet.id,
        targetSheetName: targetSheet.name,
      });
    }
    items.sort((left, right) => (
      left.name.localeCompare(right.name, undefined, { sensitivity: "base" })
      || (left.scope.kind === right.scope.kind
        ? 0
        : left.scope.kind === "workbook" ? -1 : 1)
      || left.id.localeCompare(right.id)
    ));
    const selectionRange = state.selection.ranges.length === 1
      ? state.selection.ranges[0]
      : undefined;
    const selectionBounds = normalizeBounds(selectionRange ?? {
      start: state.selection.activeCell,
      end: state.selection.activeCell,
    });
    const activeSheet = document.sheets[state.activeSheetId];

    return {
      activeSheetId: state.activeSheetId,
      items,
      selectionReference: activeSheet && selectionRange
        ? formatAbsoluteReference(
            activeSheet.name,
            selectionBounds.topLeft,
            selectionBounds.bottomRight,
          )
        : "",
      sheets,
    };
  }

  execute(command: SpreadsheetNamedRangeCommand): SpreadsheetNamedRangeCommandResult {
    if (this.context.getState().editingCell) return { ok: false, code: "invalidReference" };
    switch (command.kind) {
      case "createNamedRange":
        return this.create(command);
      case "updateNamedRange":
        return this.update(command);
      case "deleteNamedRange":
        return this.remove(command.id);
      case "deleteNamedRanges":
        return this.removeMany(command.ids);
      case "navigateToNamedRange":
        return this.navigate(command.id);
      case "renameTableName":
        return this.renameTableName(command.id, command.name);
    }
  }

  dispatch(command: unknown): SpreadsheetNamedRangeCommandResult {
    return isNamedRangeCommand(command)
      ? this.execute(command)
      : { ok: false, code: "invalidReference" };
  }

  private create(
    command: Extract<SpreadsheetNamedRangeCommand, { kind: "createNamedRange" }>,
  ): SpreadsheetNamedRangeCommandResult {
    const validation = this.validateDefinition(
      command.name,
      command.scope,
      command.reference,
      undefined,
      command.comment,
    );
    if (!validation.ok) return validation;
    const id = getNamedRangeStorageKey(command.name, command.scope);
    const changed = this.context.withDocumentHistoryResult(
      () => validation.kind === "range"
        ? this.context.engine.defineNamedRange(command.name, {
            sheetId: validation.sheetId,
            start: validation.start,
            end: validation.end,
            scope: command.scope,
            ...(command.comment ? { comment: command.comment } : {}),
          })
        : this.context.engine.defineNamedFormula(command.name, {
            refersTo: validation.refersTo,
            baseSheetId: this.context.getState().activeSheetId,
            baseCell: this.context.getState().selection.activeCell,
            scope: command.scope,
            ...(command.comment ? { comment: command.comment } : {}),
          }),
      Boolean,
    );
    return changed ? { ok: true, id } : { ok: false, code: "duplicateName" };
  }

  private update(
    command: Extract<SpreadsheetNamedRangeCommand, { kind: "updateNamedRange" }>,
  ): SpreadsheetNamedRangeCommandResult {
    const current = this.context.engine.getNamedRangeByStorageKey(command.id);
    if (!current) return { ok: false, code: "notFound" };
    if (current.source) return { ok: false, code: "generatedRange" };
    const currentScope = getNamedRangeScope(current);
    if (
      getNamedRangeStorageKey(current.name, currentScope)
      !== getNamedRangeStorageKey(current.name, command.scope)
    ) {
      return { ok: false, code: "scopeChangeNotAllowed" };
    }
    const validation = this.validateDefinition(
      command.name,
      command.scope,
      command.reference,
      command.id,
      command.comment,
    );
    if (!validation.ok) return validation;

    const nextName = command.name.trim();
    const nextId = getNamedRangeStorageKey(command.name, command.scope);
    const nameChanged = current.name !== nextName;
    const changed = this.context.withDocumentHistoryResult(() => {
      let mutated = false;
      if (nameChanged) {
        const renamed = this.context.engine.renameNamedRange(
          current.name,
          command.name,
          currentScope,
        );
        if (!renamed) return false;
        mutated = true;
      }
      const defined = validation.kind === "range"
        ? this.context.engine.defineNamedRange(command.name, {
            sheetId: validation.sheetId,
            start: validation.start,
            end: validation.end,
            scope: command.scope,
            ...(command.comment ? { comment: command.comment } : {}),
          })
        : this.context.engine.defineNamedFormula(command.name, {
            refersTo: validation.refersTo,
            baseSheetId: current.refersTo
              ? current.sheetId
              : this.context.getState().activeSheetId,
            baseCell: current.refersTo
              ? current.baseCell ?? current.start
              : this.context.getState().selection.activeCell,
            scope: command.scope,
            ...(command.comment ? { comment: command.comment } : {}),
          });
      return defined || mutated;
    }, Boolean);
    if (!changed && nameChanged) {
      return { ok: false, code: "duplicateName" };
    }
    return { ok: true, id: nextId };
  }

  private remove(id: string): SpreadsheetNamedRangeCommandResult {
    const current = this.context.engine.getNamedRangeByStorageKey(id);
    if (!current) return { ok: false, code: "notFound" };
    if (current.source) return { ok: false, code: "generatedRange" };
    const changed = this.context.withDocumentHistoryResult(
      () => this.context.engine.removeNamedRange(current.name, getNamedRangeScope(current)),
      Boolean,
    );
    return changed ? { ok: true } : { ok: false, code: "notFound" };
  }

  private renameTableName(
    id: string,
    name: string,
  ): SpreadsheetNamedRangeCommandResult {
    if (!id.startsWith("table:")) return { ok: false, code: "notFound" };
    const tableId = id.slice("table:".length);
    const table = this.context.engine.getTable(tableId);
    if (!table) return { ok: false, code: "notFound" };
    const nextName = name.trim();
    if (!nextName) return { ok: false, code: "emptyName" };
    if (!isValidSpreadsheetTableName(nextName)) {
      return { ok: false, code: "invalidName" };
    }
    if (nextName === table.name) return { ok: true, id };
    const changed = this.context.withDocumentHistoryResult(
      () => this.context.engine.renameTable(table.id, nextName),
      Boolean,
    );
    return changed ? { ok: true, id } : { ok: false, code: "duplicateName" };
  }

  private removeMany(ids: string[]): SpreadsheetNamedRangeCommandResult {
    const uniqueIds = [...new Set(ids)];
    const namedRanges = uniqueIds.map((id) => (
      this.context.engine.getNamedRangeByStorageKey(id)
    ));
    if (namedRanges.some((namedRange) => !namedRange)) {
      return { ok: false, code: "notFound" };
    }
    if (namedRanges.some((namedRange) => namedRange?.source)) {
      return { ok: false, code: "generatedRange" };
    }
    const changed = this.context.withDocumentHistoryResult(() => {
      let removed = false;
      for (const namedRange of namedRanges) {
        if (!namedRange) continue;
        removed = this.context.engine.removeNamedRange(
          namedRange.name,
          getNamedRangeScope(namedRange),
        ) || removed;
      }
      return removed;
    }, Boolean);
    return changed ? { ok: true } : { ok: false, code: "notFound" };
  }

  private navigate(id: string): SpreadsheetNamedRangeCommandResult {
    if (id.startsWith("table:")) {
      const table = this.context.engine.getTable(id.slice("table:".length));
      if (!table || !this.context.engine.getSheet(table.sheetId)) {
        return { ok: false, code: "notFound" };
      }
      const bounds = normalizeBounds(table.range);
      this.context.setState({
        activeSheetId: table.sheetId,
        selection: this.context.buildSelectionState(
          bounds.topLeft,
          bounds.bottomRight,
          table.sheetId,
        ),
      });
      this.context.setSelectionFocus(bounds.topLeft, table.sheetId);
      this.context.dismissClipboardOverlay();
      return { ok: true, id };
    }
    const namedRange = this.context.engine.getNamedRangeByStorageKey(id);
    if (
      !namedRange
      || namedRange.refersTo
      || namedRange.referenceError
      || !this.context.engine.getSheet(namedRange.sheetId)
    ) {
      return { ok: false, code: "notFound" };
    }
    this.context.setState({
      activeSheetId: namedRange.sheetId,
      selection: this.context.buildSelectionState(
        namedRange.start,
        namedRange.end,
        namedRange.sheetId,
      ),
    });
    this.context.setSelectionFocus(namedRange.start, namedRange.sheetId);
    this.context.dismissClipboardOverlay();
    return { ok: true, id };
  }

  private validateDefinition(
    name: string,
    scope: NamedRangeScope,
    reference: string,
    currentId?: string,
    comment?: string,
  ):
    | { ok: true; kind: "range"; sheetId: string; start: CellCoord; end: CellCoord }
    | { ok: true; kind: "formula"; refersTo: string }
    | { ok: false; code: SpreadsheetNamedRangeErrorCode } {
    const trimmedName = name.trim();
    if (!trimmedName) return { ok: false, code: "emptyName" };
    if ((comment?.length ?? 0) > 255) return { ok: false, code: "commentTooLong" };
    if (!isValidNamedRangeName(trimmedName)) return { ok: false, code: "invalidName" };
    const document = this.context.engine.getState();
    if (scope.kind === "worksheet" && !document.sheets[scope.sheetId]) {
      return { ok: false, code: "unknownSheet" };
    }
    const id = getNamedRangeStorageKey(trimmedName, scope);
    if (id !== currentId && document.namedRanges[id]) {
      return { ok: false, code: "duplicateName" };
    }
    if (Object.values(document.tables).some(
      (table) => normalizeNamedRangeKey(table.name) === normalizeNamedRangeKey(trimmedName),
    )) return { ok: false, code: "tableNameConflict" };

    const trimmedReference = reference.trim();
    if (!trimmedReference) return { ok: false, code: "emptyReference" };
    if (!trimmedReference.startsWith("=")) {
      const result = this.context.engine.resolveGoToTarget(
        trimmedReference,
        this.context.getState().activeSheetId,
      );
      if (!result.ok) {
        return {
          ok: false,
          code: result.code === "unknownSheet" ? "unknownSheet" : "invalidReference",
        };
      }
      if (result.target.kind !== "reference" || result.target.wholeAxis) {
        return { ok: false, code: "invalidReference" };
      }
      const bounds = normalizeBounds(result.target.range);
      return {
        ok: true,
        kind: "range",
        sheetId: result.target.sheetId,
        start: bounds.topLeft,
        end: bounds.bottomRight,
      };
    }

    const settings = this.context.engine.getSettings();
    const refersTo = canonicalizeFormulaInput(trimmedReference, {
      locale: settings.locale,
      functionLanguage: settings.functionLanguage,
      decimalSeparator: settings.decimalSeparator,
      functionRegistry: this.context.engine.getFormulaFunctionRegistry(),
    });
    const expression = getFormulaExpression(refersTo);
    if (expression === null) return { ok: false, code: "invalidReference" };

    let ast: ASTNode;
    try {
      ast = parse(tokenize(expression), {
        functionRegistry: this.context.engine.getFormulaFunctionRegistry(),
      });
    } catch {
      return { ok: false, code: "invalidReference" };
    }

    const isAbsoluteCell = ast.type === "cellRef"
      && ast.ref.absRow
      && ast.ref.absCol;
    const isAbsoluteRange = ast.type === "range"
      && ast.start.absRow
      && ast.start.absCol
      && ast.end.absRow
      && ast.end.absCol;
    if (!isAbsoluteCell && !isAbsoluteRange) {
      return { ok: true, kind: "formula", refersTo };
    }

    const result = this.context.engine.resolveGoToTarget(
      expression,
      this.context.getState().activeSheetId,
    );
    if (!result.ok) {
      return {
        ok: false,
        code: result.code === "unknownSheet" ? "unknownSheet" : "invalidReference",
      };
    }
    if (result.target.kind !== "reference" || result.target.wholeAxis) {
      return { ok: false, code: "invalidReference" };
    }
    const bounds = normalizeBounds(result.target.range);
    return {
      ok: true,
      kind: "range",
      sheetId: result.target.sheetId,
      start: bounds.topLeft,
      end: bounds.bottomRight,
    };
  }
}
