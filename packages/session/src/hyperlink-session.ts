import { coordToLabel } from "@msheet/core/cell-address";
import { getVisibleNamedRanges } from "@msheet/core/named-ranges";
import type {
  CellCoord,
  CellHyperlink,
  SelectionState,
} from "@msheet/core/types";
import type {
  SpreadsheetEngine,
  SpreadsheetGoToResult,
} from "@msheet/workbook";

export type SpreadsheetHyperlinkTargetKind =
  | "url"
  | "email"
  | "sheet"
  | "range"
  | "namedRange";

export interface SpreadsheetHyperlinkAuthoringDraft {
  displayText: string;
  sheetId: string;
  targetKind: SpreadsheetHyperlinkTargetKind;
  targetText: string;
  tooltip: string;
}

export type SpreadsheetHyperlinkTargetInput =
  | { kind: "url"; url: string }
  | { kind: "email"; address: string }
  | { kind: "sheet"; sheetId: string }
  | { kind: "range"; sheetId: string; reference: string }
  | { kind: "namedRange"; name: string };

interface SpreadsheetHyperlinkCellCommandBase {
  sheetId: string;
  row: number;
  col: number;
}

export type SpreadsheetHyperlinkCommand =
  | (SpreadsheetHyperlinkCellCommandBase & {
      kind: "createHyperlink" | "updateHyperlink";
      displayText: string;
      target: SpreadsheetHyperlinkTargetInput;
      tooltip?: string;
    })
  | (SpreadsheetHyperlinkCellCommandBase & { kind: "removeHyperlink" })
  | (SpreadsheetHyperlinkCellCommandBase & { kind: "activateHyperlink" });

export type SpreadsheetHyperlinkErrorCode =
  | "alreadyExists"
  | "editing"
  | "invalidEmail"
  | "invalidReference"
  | "invalidUrl"
  | "missingTarget"
  | "noHyperlink"
  | "notActiveCell"
  | "unknownName"
  | "unknownSheet"
  | "unsafeProtocol"
  | "writeRejected";

export type SpreadsheetHyperlinkCommandResult =
  | {
      ok: true;
      mode: "created" | "updated" | "removed" | "navigated" | "externalRequested";
    }
  | { ok: false; code: SpreadsheetHyperlinkErrorCode };

export type SpreadsheetHyperlinkHostEvent =
  | { id: number; kind: "external"; url: string }
  | { id: number; kind: "blocked"; code: "unsafeProtocol" };

type SpreadsheetHyperlinkHostEventInput =
  | { kind: "external"; url: string }
  | { kind: "blocked"; code: "unsafeProtocol" };

export interface SpreadsheetHyperlinkSheetReadModel {
  id: string;
  name: string;
}

export interface SpreadsheetHyperlinkAuthoringReadModel {
  activeCell: SpreadsheetHyperlinkCellCommandBase;
  command: Extract<
    SpreadsheetHyperlinkCommand,
    { kind: "createHyperlink" | "updateHyperlink" }
  > | null;
  draft: SpreadsheetHyperlinkAuthoringDraft;
  enabled: boolean;
  errorCode: SpreadsheetHyperlinkErrorCode | null;
  existing: boolean;
  namedRangeNames: string[];
  sheets: SpreadsheetHyperlinkSheetReadModel[];
  activateCommand?: Extract<SpreadsheetHyperlinkCommand, { kind: "activateHyperlink" }>;
  removeCommand?: Extract<SpreadsheetHyperlinkCommand, { kind: "removeHyperlink" }>;
}

interface HyperlinkSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface HyperlinkSessionContext {
  engine: SpreadsheetEngine;
  getState(): HyperlinkSessionState;
  navigateTo(target: string): SpreadsheetGoToResult;
  notify(): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetHyperlinkSessionApi {
  dispatch(command: unknown): SpreadsheetHyperlinkCommandResult;
  execute(command: SpreadsheetHyperlinkCommand): SpreadsheetHyperlinkCommandResult;
  getAuthoringReadModel(
    draft?: Partial<SpreadsheetHyperlinkAuthoringDraft>,
  ): SpreadsheetHyperlinkAuthoringReadModel;
  takeHostEvent(): SpreadsheetHyperlinkHostEvent | null;
}

interface ResolvedHyperlinkAuthoringInput {
  displayText: string;
  hyperlink: CellHyperlink;
}

let nextHyperlinkHostEventId = 1;

function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function formatRangeReference(hyperlink: Extract<CellHyperlink, { kind: "range" }>): string {
  const start = coordToLabel(hyperlink.range.start);
  const end = coordToLabel(hyperlink.range.end);
  return start === end ? start : `${start}:${end}`;
}

function externalHyperlinkUrl(hyperlink: Extract<CellHyperlink, { kind: "external" }>): string {
  if (!hyperlink.location) return hyperlink.target;
  return `${hyperlink.target.replace(/#.*$/, "")}#${hyperlink.location.replace(/^#/, "")}`;
}

interface ParsedExternalUrl {
  readonly href: string;
  readonly hostname: string;
  readonly pathname: string;
  readonly protocol: string;
}

type ExternalUrlConstructor = new (input: string) => ParsedExternalUrl;

function parseExternalUrl(value: string): ParsedExternalUrl | null {
  const UrlConstructor = (globalThis as unknown as {
    URL?: ExternalUrlConstructor;
  }).URL;
  if (!UrlConstructor) return null;
  try {
    return new UrlConstructor(value);
  } catch {
    return null;
  }
}

export function isSupportedExternalHyperlinkUrl(value: string): boolean {
  if (/\p{Cc}|\s/u.test(value)) return false;
  const parsed = parseExternalUrl(value);
  if (!parsed) return false;
  const protocol = parsed.protocol.toLowerCase();
  if (protocol === "http:" || protocol === "https:") {
    return parsed.hostname.length > 0;
  }
  return protocol === "mailto:" && /^[^@\s]+@[^@\s]+$/.test(parsed.pathname);
}

function normalizeAuthoredHttpUrl(value: string):
  | { ok: true; value: string }
  | { ok: false; code: "invalidUrl" | "unsafeProtocol" } {
  const bareHostWithPort = /^(?:\[[^\]]+\]|[^:/?#\s]+):\d+(?:[/?#]|$)/.test(value);
  const explicitScheme = bareHostWithPort
    ? null
    : /^([a-z][a-z0-9+.-]*):/i.exec(value)?.[1]?.toLowerCase() ?? null;
  if (explicitScheme && explicitScheme !== "http" && explicitScheme !== "https") {
    return { ok: false, code: "unsafeProtocol" };
  }
  const normalized = explicitScheme ? value : `https://${value}`;
  const parsed = parseExternalUrl(normalized);
  if (
    !parsed
    || (parsed.protocol !== "http:" && parsed.protocol !== "https:")
    || !parsed.hostname
  ) {
    return { ok: false, code: "invalidUrl" };
  }
  return { ok: true, value: parsed.href };
}

function isCellCommandBase(command: Record<string, unknown>): boolean {
  return typeof command.sheetId === "string"
    && Number.isInteger(command.row)
    && Number.isInteger(command.col);
}

function isTargetInput(value: unknown): value is SpreadsheetHyperlinkTargetInput {
  if (!value || typeof value !== "object" || !("kind" in value)) return false;
  const candidate = value as Record<string, unknown>;
  switch (candidate.kind) {
    case "url":
      return typeof candidate.url === "string";
    case "email":
      return typeof candidate.address === "string";
    case "sheet":
      return typeof candidate.sheetId === "string";
    case "range":
      return typeof candidate.sheetId === "string" && typeof candidate.reference === "string";
    case "namedRange":
      return typeof candidate.name === "string";
    default:
      return false;
  }
}

function isSpreadsheetHyperlinkCommand(command: unknown): command is SpreadsheetHyperlinkCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) return false;
  const candidate = command as Record<string, unknown>;
  if (!isCellCommandBase(candidate)) return false;
  if (candidate.kind === "removeHyperlink" || candidate.kind === "activateHyperlink") return true;
  return (candidate.kind === "createHyperlink" || candidate.kind === "updateHyperlink")
    && typeof candidate.displayText === "string"
    && isTargetInput(candidate.target)
    && (candidate.tooltip === undefined || typeof candidate.tooltip === "string");
}

export class HyperlinkSessionFacet implements SpreadsheetHyperlinkSessionApi {
  private readonly hostEvents: SpreadsheetHyperlinkHostEvent[] = [];

  constructor(private readonly context: HyperlinkSessionContext) {}

  getAuthoringReadModel(
    draft: Partial<SpreadsheetHyperlinkAuthoringDraft> = {},
  ): SpreadsheetHyperlinkAuthoringReadModel {
    const state = this.context.getState();
    const activeCell = {
      sheetId: state.activeSheetId,
      row: state.selection.activeCell.row,
      col: state.selection.activeCell.col,
    };
    const cell = this.context.engine.getCellData(
      activeCell.sheetId,
      activeCell.row,
      activeCell.col,
    );
    const existing = cell?.hyperlink;
    const initialDraft = this.createInitialDraft(existing, cell?.input ?? "", state.activeSheetId);
    const resolvedDraft = { ...initialDraft, ...draft };
    const validation = this.resolveAuthoringInput(resolvedDraft, state.activeSheetId);
    const editing = state.editingCell !== null;
    const command = !editing && validation.ok
      ? {
          ...activeCell,
          kind: existing ? "updateHyperlink" as const : "createHyperlink" as const,
          displayText: validation.value.displayText,
          target: this.targetInputFromDraft(resolvedDraft),
          ...(resolvedDraft.tooltip.trim() ? { tooltip: resolvedDraft.tooltip.trim() } : {}),
        }
      : null;
    const document = this.context.engine.getState();
    const sheets = document.sheetOrder.flatMap((id) => {
      const sheet = document.sheets[id];
      return sheet?.visibility === "visible" ? [{ id, name: sheet.name }] : [];
    });
    const namedRangeNames = getVisibleNamedRanges(document.namedRanges, state.activeSheetId)
      .filter((namedRange) => (
        !namedRange.refersTo
        && !namedRange.referenceError
        && this.context.engine.getSheetVisibility(namedRange.sheetId) === "visible"
      ))
      .map((namedRange) => namedRange.name)
      .filter((name, index, names) => names.indexOf(name) === index)
      .sort((left, right) => left.localeCompare(right));

    return {
      activeCell,
      command,
      draft: resolvedDraft,
      enabled: command !== null,
      errorCode: editing
        ? "editing"
        : validation.ok
          ? null
          : validation.code,
      existing: Boolean(existing),
      namedRangeNames,
      sheets,
      ...(existing
        ? {
            activateCommand: { ...activeCell, kind: "activateHyperlink" as const },
            removeCommand: { ...activeCell, kind: "removeHyperlink" as const },
          }
        : {}),
    };
  }

  execute(command: SpreadsheetHyperlinkCommand): SpreadsheetHyperlinkCommandResult {
    switch (command.kind) {
      case "createHyperlink":
      case "updateHyperlink":
        return this.applyAuthoringCommand(command);
      case "removeHyperlink":
        return this.remove(command);
      case "activateHyperlink":
        return this.activate(command);
    }
  }

  dispatch(command: unknown): SpreadsheetHyperlinkCommandResult {
    return isSpreadsheetHyperlinkCommand(command)
      ? this.execute(command)
      : { ok: false, code: "invalidReference" };
  }

  takeHostEvent(): SpreadsheetHyperlinkHostEvent | null {
    return this.hostEvents.shift() ?? null;
  }

  private createInitialDraft(
    hyperlink: CellHyperlink | undefined,
    input: string,
    activeSheetId: string,
  ): SpreadsheetHyperlinkAuthoringDraft {
    if (!hyperlink) {
      return {
        displayText: input,
        sheetId: activeSheetId,
        targetKind: "url",
        targetText: "",
        tooltip: "",
      };
    }
    if (hyperlink.kind === "external") {
      const email = hyperlink.target.toLowerCase().startsWith("mailto:");
      return {
        displayText: input || hyperlink.display || "",
        sheetId: activeSheetId,
        targetKind: email ? "email" : "url",
        targetText: email ? hyperlink.target.slice(7) : externalHyperlinkUrl(hyperlink),
        tooltip: hyperlink.tooltip ?? "",
      };
    }
    if (hyperlink.kind === "range") {
      return {
        displayText: input || hyperlink.display || "",
        sheetId: hyperlink.sheetId,
        targetKind: "range",
        targetText: formatRangeReference(hyperlink),
        tooltip: hyperlink.tooltip ?? "",
      };
    }
    return {
      displayText: input || hyperlink.display || "",
      sheetId: activeSheetId,
      targetKind: "namedRange",
      targetText: hyperlink.name,
      tooltip: hyperlink.tooltip ?? "",
    };
  }

  private targetInputFromDraft(
    draft: SpreadsheetHyperlinkAuthoringDraft,
  ): SpreadsheetHyperlinkTargetInput {
    switch (draft.targetKind) {
      case "url":
        return { kind: "url", url: draft.targetText };
      case "email":
        return { kind: "email", address: draft.targetText };
      case "sheet":
        return { kind: "sheet", sheetId: draft.sheetId };
      case "range":
        return { kind: "range", sheetId: draft.sheetId, reference: draft.targetText };
      case "namedRange":
        return { kind: "namedRange", name: draft.targetText };
    }
  }

  private draftFromCommand(
    command: Extract<
      SpreadsheetHyperlinkCommand,
      { kind: "createHyperlink" | "updateHyperlink" }
    >,
  ): SpreadsheetHyperlinkAuthoringDraft {
    const common = {
      displayText: command.displayText,
      tooltip: command.tooltip ?? "",
    };
    switch (command.target.kind) {
      case "url":
        return {
          ...common,
          sheetId: command.sheetId,
          targetKind: "url",
          targetText: command.target.url,
        };
      case "email":
        return {
          ...common,
          sheetId: command.sheetId,
          targetKind: "email",
          targetText: command.target.address,
        };
      case "sheet":
        return {
          ...common,
          sheetId: command.target.sheetId,
          targetKind: "sheet",
          targetText: "",
        };
      case "range":
        return {
          ...common,
          sheetId: command.target.sheetId,
          targetKind: "range",
          targetText: command.target.reference,
        };
      case "namedRange":
        return {
          ...common,
          sheetId: command.sheetId,
          targetKind: "namedRange",
          targetText: command.target.name,
        };
    }
  }

  private resolveAuthoringInput(
    draft: SpreadsheetHyperlinkAuthoringDraft,
    hostSheetId: string,
  ):
    | { ok: true; value: ResolvedHyperlinkAuthoringInput }
    | { ok: false; code: SpreadsheetHyperlinkErrorCode } {
    const targetText = draft.targetText.trim();
    if (draft.targetKind !== "sheet" && !targetText) {
      return { ok: false, code: "missingTarget" };
    }
    const tooltip = draft.tooltip.trim();
    let hyperlink: CellHyperlink;
    let fallbackDisplay = targetText;

    switch (draft.targetKind) {
      case "url": {
        const normalized = normalizeAuthoredHttpUrl(targetText);
        if (!normalized.ok) return normalized;
        hyperlink = { kind: "external", target: normalized.value };
        fallbackDisplay = normalized.value;
        break;
      }
      case "email": {
        const address = targetText.replace(/^mailto:/i, "");
        if (!/^[^\s@]+@[^\s@]+$/.test(address)) {
          return { ok: false, code: "invalidEmail" };
        }
        hyperlink = { kind: "external", target: `mailto:${address}` };
        fallbackDisplay = address;
        break;
      }
      case "sheet": {
        const sheet = this.context.engine.getSheet(draft.sheetId);
        if (!sheet || sheet.visibility !== "visible") {
          return { ok: false, code: "unknownSheet" };
        }
        hyperlink = {
          kind: "range",
          sheetId: sheet.id,
          range: {
            start: { row: 0, col: 0 },
            end: { row: 0, col: 0 },
          },
        };
        fallbackDisplay = sheet.name;
        break;
      }
      case "range": {
        const sheet = this.context.engine.getSheet(draft.sheetId);
        if (!sheet || sheet.visibility !== "visible") {
          return { ok: false, code: "unknownSheet" };
        }
        const resolved = this.context.engine.resolveGoToTarget(
          `${quoteSheetName(sheet.name)}!${targetText}`,
          hostSheetId,
        );
        if (
          !resolved.ok
          || resolved.target.kind !== "reference"
          || resolved.target.wholeAxis
          || resolved.target.sheetId !== sheet.id
        ) return { ok: false, code: "invalidReference" };
        hyperlink = {
          kind: "range",
          sheetId: sheet.id,
          range: {
            start: { ...resolved.target.range.start },
            end: { ...resolved.target.range.end },
          },
        };
        fallbackDisplay = `${sheet.name}!${targetText}`;
        break;
      }
      case "namedRange": {
        const namedRange = this.context.engine.getNamedRange(targetText, hostSheetId);
        if (!namedRange || namedRange.refersTo || namedRange.referenceError) {
          return { ok: false, code: "unknownName" };
        }
        if (this.context.engine.getSheetVisibility(namedRange.sheetId) !== "visible") {
          return { ok: false, code: "unknownSheet" };
        }
        hyperlink = { kind: "namedRange", name: namedRange.name };
        fallbackDisplay = namedRange.name;
        break;
      }
    }

    const displayText = draft.displayText || fallbackDisplay;
    hyperlink = {
      ...hyperlink,
      display: displayText,
      ...(tooltip ? { tooltip } : {}),
    };
    return { ok: true, value: { displayText, hyperlink } };
  }

  private applyAuthoringCommand(
    command: Extract<
      SpreadsheetHyperlinkCommand,
      { kind: "createHyperlink" | "updateHyperlink" }
    >,
  ): SpreadsheetHyperlinkCommandResult {
    const state = this.context.getState();
    if (state.editingCell) return { ok: false, code: "editing" };
    if (
      command.sheetId !== state.activeSheetId
      || command.row !== state.selection.activeCell.row
      || command.col !== state.selection.activeCell.col
    ) return { ok: false, code: "notActiveCell" };
    const current = this.context.engine.getCellData(command.sheetId, command.row, command.col);
    const exists = Boolean(current?.hyperlink);
    if (command.kind === "createHyperlink" && exists) {
      return { ok: false, code: "alreadyExists" };
    }
    if (command.kind === "updateHyperlink" && !exists) {
      return { ok: false, code: "noHyperlink" };
    }
    const validation = this.resolveAuthoringInput(this.draftFromCommand(command), command.sheetId);
    if (!validation.ok) return validation;
    const inputChanged = (current?.input ?? "") !== validation.value.displayText;
    const changed = this.context.withDocumentHistoryResult(() => {
      if (inputChanged) {
        const write = this.context.engine.setCellInput(
          command.sheetId,
          command.row,
          command.col,
          validation.value.displayText,
        );
        if (!write.ok) return false;
      }
      const linkChanged = this.context.engine.setCellHyperlink(
        command.sheetId,
        command.row,
        command.col,
        validation.value.hyperlink,
      );
      return inputChanged || linkChanged;
    }, Boolean);
    if (!changed) return { ok: false, code: "writeRejected" };
    return { ok: true, mode: command.kind === "createHyperlink" ? "created" : "updated" };
  }

  private remove(
    command: Extract<SpreadsheetHyperlinkCommand, { kind: "removeHyperlink" }>,
  ): SpreadsheetHyperlinkCommandResult {
    const current = this.context.engine.getCellData(command.sheetId, command.row, command.col);
    if (!current?.hyperlink) return { ok: false, code: "noHyperlink" };
    const removed = this.context.withDocumentHistoryResult(
      () => this.context.engine.removeCellHyperlink(command.sheetId, command.row, command.col),
      Boolean,
    );
    return removed ? { ok: true, mode: "removed" } : { ok: false, code: "writeRejected" };
  }

  private activate(
    command: Extract<SpreadsheetHyperlinkCommand, { kind: "activateHyperlink" }>,
  ): SpreadsheetHyperlinkCommandResult {
    const hyperlink = this.context.engine.getCellData(
      command.sheetId,
      command.row,
      command.col,
    )?.hyperlink;
    if (!hyperlink) return { ok: false, code: "noHyperlink" };
    if (hyperlink.kind === "external") {
      const url = externalHyperlinkUrl(hyperlink);
      if (!isSupportedExternalHyperlinkUrl(url)) {
        this.pushHostEvent({ kind: "blocked", code: "unsafeProtocol" });
        return { ok: false, code: "unsafeProtocol" };
      }
      this.pushHostEvent({ kind: "external", url });
      return { ok: true, mode: "externalRequested" };
    }

    const target = hyperlink.kind === "namedRange"
      ? hyperlink.name
      : (() => {
          const sheet = this.context.engine.getSheet(hyperlink.sheetId);
          return sheet
            ? `${quoteSheetName(sheet.name)}!${formatRangeReference(hyperlink)}`
            : "";
        })();
    if (!target) return { ok: false, code: "unknownSheet" };
    const result = this.context.navigateTo(target);
    if (!result.ok) {
      return {
        ok: false,
        code: result.code === "unknownSheet"
          ? "unknownSheet"
          : result.code === "unknownName"
            ? "unknownName"
            : "invalidReference",
      };
    }
    return { ok: true, mode: "navigated" };
  }

  private pushHostEvent(event: SpreadsheetHyperlinkHostEventInput): void {
    this.hostEvents.push({ ...event, id: nextHyperlinkHostEventId++ } as SpreadsheetHyperlinkHostEvent);
    this.context.notify();
  }
}
