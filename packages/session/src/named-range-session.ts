import { normalizeBounds } from "@msheet/core/bounds";
import { colToLetter } from "@msheet/core/cell-address";
import {
  getNamedRangeScope,
  getNamedRangeStorageKey,
  isValidNamedRangeName,
  normalizeNamedRangeKey,
} from "@msheet/core/named-ranges";
import type {
  CellCoord,
  NamedRangeScope,
  SelectionState,
} from "@msheet/core/types";
import type { SessionKernel } from "./session-kernel";

export type SpreadsheetNamedRangeErrorCode =
  | "duplicateName"
  | "emptyName"
  | "emptyReference"
  | "generatedRange"
  | "invalidName"
  | "invalidReference"
  | "notFound"
  | "tableNameConflict"
  | "unknownSheet";

export type SpreadsheetNamedRangeCommand =
  | {
      kind: "createNamedRange";
      name: string;
      reference: string;
      scope: NamedRangeScope;
    }
  | {
      id: string;
      kind: "updateNamedRange";
      name: string;
      reference: string;
      scope: NamedRangeScope;
    }
  | {
      id: string;
      kind: "deleteNamedRange";
    }
  | {
      id: string;
      kind: "navigateToNamedRange";
    };

export type SpreadsheetNamedRangeCommandResult =
  | { ok: true; id?: string }
  | { ok: false; code: SpreadsheetNamedRangeErrorCode };

export interface SpreadsheetNamedRangeItemReadModel {
  editable: boolean;
  id: string;
  name: string;
  reference: string;
  scope: NamedRangeScope;
  scopeSheetName?: string;
  targetSheetId: string;
  targetSheetName: string;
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
        && isNamedRangeScope(candidate.scope);
    case "updateNamedRange":
      return typeof candidate.id === "string"
        && typeof candidate.name === "string"
        && typeof candidate.reference === "string"
        && isNamedRangeScope(candidate.scope);
    case "deleteNamedRange":
    case "navigateToNamedRange":
      return typeof candidate.id === "string";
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
    const items = Object.entries(document.namedRanges).flatMap(([id, namedRange]) => {
      const targetSheet = document.sheets[namedRange.sheetId];
      if (!targetSheet) return [];
      const scope = getNamedRangeScope(namedRange);
      const scopeSheetName = scope.kind === "worksheet"
        ? document.sheets[scope.sheetId]?.name
        : undefined;
      return [{
        editable: !namedRange.source,
        id,
        name: namedRange.name,
        reference: formatAbsoluteReference(
          targetSheet.name,
          namedRange.start,
          namedRange.end,
        ),
        scope,
        ...(scopeSheetName ? { scopeSheetName } : {}),
        targetSheetId: targetSheet.id,
        targetSheetName: targetSheet.name,
      }];
    }).sort((left, right) => (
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
      case "navigateToNamedRange":
        return this.navigate(command.id);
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
    const validation = this.validateDefinition(command.name, command.scope, command.reference);
    if (!validation.ok) return validation;
    const id = getNamedRangeStorageKey(command.name, command.scope);
    const changed = this.context.withDocumentHistoryResult(
      () => this.context.engine.defineNamedRange(command.name, {
        sheetId: validation.sheetId,
        start: validation.start,
        end: validation.end,
        scope: command.scope,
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
    const validation = this.validateDefinition(
      command.name,
      command.scope,
      command.reference,
      command.id,
    );
    if (!validation.ok) return validation;

    const currentScope = getNamedRangeScope(current);
    const nextName = command.name.trim();
    const nextId = getNamedRangeStorageKey(command.name, command.scope);
    const nameChanged = current.name !== nextName;
    const scopeChanged = getNamedRangeStorageKey(current.name, currentScope)
      !== getNamedRangeStorageKey(current.name, command.scope);
    const rollbackSnapshot = scopeChanged
      ? this.context.engine.createDocumentSnapshot()
      : null;
    const changed = this.context.withDocumentHistoryResult(() => {
      if (scopeChanged) {
        if (!this.context.engine.removeNamedRange(current.name, currentScope)) return false;
        const defined = this.context.engine.defineNamedRange(command.name, {
          sheetId: validation.sheetId,
          start: validation.start,
          end: validation.end,
          scope: command.scope,
        });
        if (!defined && rollbackSnapshot) {
          this.context.engine.replaceDocument(rollbackSnapshot);
        }
        return defined;
      }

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
      return this.context.engine.defineNamedRange(command.name, {
        sheetId: validation.sheetId,
        start: validation.start,
        end: validation.end,
        scope: command.scope,
      }) || mutated;
    }, Boolean);
    if (!changed && (nameChanged || scopeChanged)) {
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

  private navigate(id: string): SpreadsheetNamedRangeCommandResult {
    const namedRange = this.context.engine.getNamedRangeByStorageKey(id);
    if (!namedRange || !this.context.engine.getSheet(namedRange.sheetId)) {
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
  ):
    | { ok: true; sheetId: string; start: CellCoord; end: CellCoord }
    | { ok: false; code: SpreadsheetNamedRangeErrorCode } {
    const trimmedName = name.trim();
    if (!trimmedName) return { ok: false, code: "emptyName" };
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

    const trimmedReference = reference.trim().replace(/^=/, "").trim();
    if (!trimmedReference) return { ok: false, code: "emptyReference" };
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
    if (result.target.kind !== "reference") {
      return { ok: false, code: "invalidReference" };
    }
    if (result.target.wholeAxis) {
      return { ok: false, code: "invalidReference" };
    }
    const bounds = normalizeBounds(result.target.range);
    return {
      ok: true,
      sheetId: result.target.sheetId,
      start: bounds.topLeft,
      end: bounds.bottomRight,
    };
  }
}
