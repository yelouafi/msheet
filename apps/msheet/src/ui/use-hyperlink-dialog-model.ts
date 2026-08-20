import { useMemo } from "react";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";
import type {
  SpreadsheetHyperlinkAuthoringDraft,
  SpreadsheetHyperlinkAuthoringReadModel,
  SpreadsheetHyperlinkCommand,
  SpreadsheetHyperlinkCommandResult,
} from "./spreadsheet-ui-session";

function getHyperlinks() {
  return getSpreadsheetSessionRuntimeBinding().session.hyperlinks;
}

export function getInitialHyperlinkDialogDraft(): SpreadsheetHyperlinkAuthoringDraft {
  return getHyperlinks().getAuthoringReadModel().draft;
}

export interface HyperlinkDialogModel {
  dispatch(command: SpreadsheetHyperlinkCommand): SpreadsheetHyperlinkCommandResult;
  viewModel: SpreadsheetHyperlinkAuthoringReadModel;
}

export function useHyperlinkDialogModel(
  draft: SpreadsheetHyperlinkAuthoringDraft,
): HyperlinkDialogModel {
  const viewModel = getHyperlinks().getAuthoringReadModel(draft);
  return useMemo(() => ({
    dispatch: (command: SpreadsheetHyperlinkCommand) => getHyperlinks().execute(command),
    viewModel,
  }), [viewModel]);
}
