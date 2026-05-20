import type {
  SpreadsheetFindErrorCode,
  SpreadsheetFindMatch,
  SpreadsheetFindNextResult,
  SpreadsheetFindOptions,
} from "@msheet/workbook";

export type SpreadsheetFindSessionOptions = Omit<SpreadsheetFindOptions, "sheetId" | "startAfter">;
export type SpreadsheetReplaceSessionOptions =
  Omit<SpreadsheetFindSessionOptions, "lookIn"> & {
    replacement: string;
  };
export type SpreadsheetReplaceResult =
  | {
      ok: true;
      match: SpreadsheetFindMatch;
      replacementCount: number;
    }
  | {
      ok: false;
      code: SpreadsheetFindErrorCode;
    };
export type SpreadsheetReplaceAllResult =
  | {
      ok: true;
      replacementCount: number;
    }
  | {
      ok: false;
      code: SpreadsheetFindErrorCode;
    };
export type SpreadsheetFindDialogCommand =
  | {
      kind: "findAll";
      options: SpreadsheetFindSessionOptions;
    }
  | {
      kind: "findNext";
      options: SpreadsheetFindSessionOptions;
    }
  | {
      kind: "replaceAll";
      options: SpreadsheetReplaceSessionOptions;
    }
  | {
      kind: "replaceMatch";
      match: SpreadsheetFindMatch;
      options: SpreadsheetReplaceSessionOptions;
    }
  | {
      kind: "replaceNext";
      options: SpreadsheetReplaceSessionOptions;
    }
  | {
      kind: "selectFindMatch";
      match: SpreadsheetFindMatch;
    };
export type SpreadsheetFindDialogCommandResult<
  T extends SpreadsheetFindDialogCommand = SpreadsheetFindDialogCommand,
> = T extends { kind: "findAll" }
  ? SpreadsheetFindMatch[]
  : T extends { kind: "findNext" }
    ? SpreadsheetFindNextResult
    : T extends { kind: "replaceAll" }
      ? SpreadsheetReplaceAllResult
      : T extends { kind: "replaceMatch" | "replaceNext" }
        ? SpreadsheetReplaceResult
        : T extends { kind: "selectFindMatch" }
          ? boolean
          : never;

export interface FindSessionContext {
  dismissClipboardOverlay(): void;
  findAll(options: SpreadsheetFindSessionOptions): SpreadsheetFindMatch[];
  findNext(options: SpreadsheetFindSessionOptions): SpreadsheetFindNextResult;
  replaceAll(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceAllResult;
  replaceMatch(
    match: SpreadsheetFindMatch,
    options: SpreadsheetReplaceSessionOptions,
  ): SpreadsheetReplaceResult;
  replaceNext(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceResult;
  selectMatch(match: SpreadsheetFindMatch): boolean;
}

export interface SpreadsheetFindSessionApi {
  findAll(options: SpreadsheetFindSessionOptions): SpreadsheetFindMatch[];
  findNext(options: SpreadsheetFindSessionOptions): SpreadsheetFindNextResult;
  replaceAll(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceAllResult;
  replaceMatch(
    match: SpreadsheetFindMatch,
    options: SpreadsheetReplaceSessionOptions,
  ): SpreadsheetReplaceResult;
  replaceNext(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceResult;
  selectMatch(match: SpreadsheetFindMatch): boolean;
  execute<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ): SpreadsheetFindDialogCommandResult<T>;
  dispatch<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ): SpreadsheetFindDialogCommandResult<T>;
}

export class FindSessionFacet implements SpreadsheetFindSessionApi {
  constructor(private readonly context: FindSessionContext) {}

  findAll(options: SpreadsheetFindSessionOptions): SpreadsheetFindMatch[] {
    return this.context.findAll(options);
  }

  findNext(options: SpreadsheetFindSessionOptions): SpreadsheetFindNextResult {
    return this.context.findNext(options);
  }

  replaceAll(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceAllResult {
    return this.context.replaceAll(options);
  }

  replaceMatch(
    match: SpreadsheetFindMatch,
    options: SpreadsheetReplaceSessionOptions,
  ): SpreadsheetReplaceResult {
    return this.context.replaceMatch(match, options);
  }

  replaceNext(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceResult {
    return this.context.replaceNext(options);
  }

  selectMatch(match: SpreadsheetFindMatch): boolean {
    return this.context.selectMatch(match);
  }

  execute<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ): SpreadsheetFindDialogCommandResult<T> {
    switch (command.kind) {
      case "findAll":
        return this.findAll(command.options) as SpreadsheetFindDialogCommandResult<T>;
      case "findNext": {
        const result = this.findNext(command.options);
        if (result.ok) {
          this.context.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "replaceAll": {
        const result = this.replaceAll(command.options);
        if (result.ok) {
          this.context.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "replaceMatch": {
        const result = this.replaceMatch(command.match, command.options);
        if (result.ok) {
          this.context.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "replaceNext": {
        const result = this.replaceNext(command.options);
        if (result.ok) {
          this.context.dismissClipboardOverlay();
        }
        return result as SpreadsheetFindDialogCommandResult<T>;
      }
      case "selectFindMatch": {
        const selected = this.selectMatch(command.match);
        if (selected) {
          this.context.dismissClipboardOverlay();
        }
        return selected as SpreadsheetFindDialogCommandResult<T>;
      }
    }
  }

  dispatch<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ): SpreadsheetFindDialogCommandResult<T> {
    return this.execute(command);
  }
}
