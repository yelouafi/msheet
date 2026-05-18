import type {
  SpreadsheetFindMatch,
  SpreadsheetFindNextResult,
  SpreadsheetFindSessionOptions,
  SpreadsheetReplaceAllResult,
  SpreadsheetReplaceResult,
  SpreadsheetReplaceSessionOptions,
} from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export interface FindDialogActions {
  findAll: (options: SpreadsheetFindSessionOptions) => SpreadsheetFindMatch[];
  findNext: (options: SpreadsheetFindSessionOptions) => SpreadsheetFindNextResult;
  replaceAll: (options: SpreadsheetReplaceSessionOptions) => SpreadsheetReplaceAllResult;
  replaceMatch: (
    match: SpreadsheetFindMatch,
    options: SpreadsheetReplaceSessionOptions,
  ) => SpreadsheetReplaceResult;
  replaceNext: (options: SpreadsheetReplaceSessionOptions) => SpreadsheetReplaceResult;
  selectFindMatch: (match: SpreadsheetFindMatch) => boolean;
}

export interface FindDialogModel {
  actions: FindDialogActions;
}

export function findAll(options: SpreadsheetFindSessionOptions): SpreadsheetFindMatch[] {
  return session.findAll(options);
}

export function findNext(options: SpreadsheetFindSessionOptions): SpreadsheetFindNextResult {
  const result = session.findNext(options);
  if (result.ok) {
    session.dismissClipboardOverlay();
  }
  return result;
}

export function replaceNext(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceResult {
  const result = session.replaceNext(options);
  if (result.ok) {
    session.dismissClipboardOverlay();
  }
  return result;
}

export function replaceMatch(
  match: SpreadsheetFindMatch,
  options: SpreadsheetReplaceSessionOptions,
): SpreadsheetReplaceResult {
  const result = session.replaceMatch(match, options);
  if (result.ok) {
    session.dismissClipboardOverlay();
  }
  return result;
}

export function replaceAll(options: SpreadsheetReplaceSessionOptions): SpreadsheetReplaceAllResult {
  const result = session.replaceAll(options);
  if (result.ok) {
    session.dismissClipboardOverlay();
  }
  return result;
}

export function selectFindMatch(match: SpreadsheetFindMatch): boolean {
  const selected = session.selectFindMatch(match);
  if (selected) {
    session.dismissClipboardOverlay();
  }
  return selected;
}

export const findDialogActions: FindDialogActions = {
  findAll,
  findNext,
  replaceAll,
  replaceMatch,
  replaceNext,
  selectFindMatch,
};

export function createFindDialogModel(): FindDialogModel {
  return {
    actions: findDialogActions,
  };
}
