import type {
  SpreadsheetGoToErrorCode,
  SpreadsheetGoToResult,
  SpreadsheetSpecialCellKind,
  SpreadsheetSpecialCellOptions,
} from "@msheet/workbook";

export type SpreadsheetGoToSpecialKind =
  | "currentRegion"
  | "lastCell"
  | "visibleCellsOnly"
  | SpreadsheetSpecialCellKind;

export type SpreadsheetGoToSpecialOptions = SpreadsheetSpecialCellOptions;

export type SpreadsheetGoToCommand =
  | {
      kind: "goTo";
      target: string;
    }
  | {
      kind: "goToSpecial";
      options?: SpreadsheetGoToSpecialOptions;
      specialKind: SpreadsheetGoToSpecialKind;
    };

export interface SpreadsheetGoToDialogViewModel {
  namedRangeNames: string[];
  recentTargets: string[];
}

export type SpreadsheetNameBoxCommand = {
  kind: "commitNameBoxValue";
  value: string;
};

export type SpreadsheetNameBoxCommitMode =
  | "defineNamedRange"
  | "goTo"
  | "noop";

export type SpreadsheetNameBoxCommitResult =
  | {
      ok: true;
      mode: SpreadsheetNameBoxCommitMode;
    }
  | {
      ok: false;
      code: SpreadsheetGoToErrorCode;
    };

export interface GoToSessionContext {
  commitNameBoxValue(value: string): SpreadsheetNameBoxCommitResult;
  dismissClipboardOverlay(): void;
  getDialogModel(): SpreadsheetGoToDialogViewModel;
  getRecentTargets(): string[];
  goTo(input: string): SpreadsheetGoToResult;
  goToSpecial(
    kind: SpreadsheetGoToSpecialKind,
    options?: SpreadsheetGoToSpecialOptions,
  ): SpreadsheetGoToResult;
}

export interface SpreadsheetGoToSessionApi {
  getRecentTargets(): string[];
  getDialogModel(): SpreadsheetGoToDialogViewModel;
  goTo(input: string): SpreadsheetGoToResult;
  goToSpecial(
    kind: SpreadsheetGoToSpecialKind,
    options?: SpreadsheetGoToSpecialOptions,
  ): SpreadsheetGoToResult;
  execute(command: SpreadsheetGoToCommand): SpreadsheetGoToResult;
  dispatch(command: unknown): SpreadsheetGoToResult;
  commitNameBoxValue(value: string): SpreadsheetNameBoxCommitResult;
  executeNameBoxCommand(command: SpreadsheetNameBoxCommand): SpreadsheetNameBoxCommitResult;
  dispatchNameBoxCommand(command: unknown): SpreadsheetNameBoxCommitResult;
}

export interface SpreadsheetCallableGoToSessionApi extends SpreadsheetGoToSessionApi {
  (input: string): SpreadsheetGoToResult;
}

export function createGoToSessionFacet(
  context: GoToSessionContext,
): SpreadsheetCallableGoToSessionApi {
  const api: SpreadsheetGoToSessionApi = {
    getRecentTargets: () => context.getRecentTargets(),
    getDialogModel: () => context.getDialogModel(),
    goTo: (input) => context.goTo(input),
    goToSpecial: (kind, options) => context.goToSpecial(kind, options),
    execute: (command) => {
      switch (command.kind) {
        case "goTo":
          return context.goTo(command.target);
        case "goToSpecial":
          return context.goToSpecial(command.specialKind, command.options);
      }
    },
    dispatch: (command) => {
      if (!isSpreadsheetGoToCommand(command)) {
        return { ok: false, code: "invalidReference" };
      }

      const result = api.execute(command);
      if (result.ok) {
        context.dismissClipboardOverlay();
      }
      return result;
    },
    commitNameBoxValue: (value) => context.commitNameBoxValue(value),
    executeNameBoxCommand: (command) => {
      switch (command.kind) {
        case "commitNameBoxValue":
          return context.commitNameBoxValue(command.value);
      }
    },
    dispatchNameBoxCommand: (command) => {
      if (!isSpreadsheetNameBoxCommand(command)) {
        return { ok: false, code: "invalidReference" };
      }

      const result = api.executeNameBoxCommand(command);
      if (result.ok && result.mode !== "noop") {
        context.dismissClipboardOverlay();
      }
      return result;
    },
  };

  return Object.assign(
    ((input: string) => api.goTo(input)) as SpreadsheetCallableGoToSessionApi,
    api,
  );
}

export function isSpreadsheetGoToCommand(command: unknown): command is SpreadsheetGoToCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "goTo") {
    return "target" in command && typeof command.target === "string";
  }
  if (command.kind === "goToSpecial") {
    return "specialKind" in command
      && isSpreadsheetGoToSpecialKind(command.specialKind)
      && (!("options" in command) || isSpreadsheetGoToSpecialOptions(command.options));
  }
  return false;
}

export function isSpreadsheetNameBoxCommand(
  command: unknown,
): command is SpreadsheetNameBoxCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "commitNameBoxValue"
    && "value" in command
    && typeof command.value === "string";
}

function isSpreadsheetGoToSpecialKind(value: unknown): value is SpreadsheetGoToSpecialKind {
  return value === "blanks"
    || value === "constants"
    || value === "currentRegion"
    || value === "errors"
    || value === "formulas"
    || value === "lastCell"
    || value === "visibleCellsOnly";
}

function isSpreadsheetGoToSpecialOptions(
  value: unknown,
): value is SpreadsheetGoToSpecialOptions | undefined {
  if (value === undefined) return true;
  if (!value || typeof value !== "object") return false;
  if (!("valueTypes" in value) || value.valueTypes === undefined) return true;
  return Array.isArray(value.valueTypes)
    && value.valueTypes.every(isSpreadsheetSpecialCellValueType);
}

function isSpreadsheetSpecialCellValueType(
  value: unknown,
): value is NonNullable<SpreadsheetGoToSpecialOptions["valueTypes"]>[number] {
  return value === "errors"
    || value === "logicals"
    || value === "numbers"
    || value === "text";
}
