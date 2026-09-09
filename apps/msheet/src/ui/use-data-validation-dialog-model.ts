import { useMemo } from "react";
import {useSpreadsheetStore} from "../store/spreadsheet-store";
import type {DisplayLanguageSetting} from "./display-language";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import type {
  FormulaReferenceEditInput,
  FormulaReferenceEditOutput,
  SpreadsheetDataValidationCommand,
  SpreadsheetDataValidationCommandResult,
  SpreadsheetDataValidationSelectionReadModel,
} from "./spreadsheet-ui-session";
import type { SelectionRange } from "./spreadsheet-ui-session";
import { useFocusedExternalModel } from "./use-focused-external-model";
import { restoreSpreadsheetSelection } from "./spreadsheet-selection-bridge";

export interface DataValidationDialogViewModel extends SpreadsheetDataValidationSelectionReadModel {}

export interface DataValidationDialogActions {
  dispatchCommand: (command: SpreadsheetDataValidationCommand) => SpreadsheetDataValidationCommandResult;
  formatFormulaReferenceRanges: (
    ranges: readonly SelectionRange[],
    refSheetId: string,
    editingSheetId: string,
  ) => string;
  isFormulaOperandInput: (value: string) => boolean;
  parseRangeText: (sheetId: string, text: string) => SelectionRange | null;
  restoreSelection: (sheetId: string, ranges: readonly SelectionRange[]) => void;
  startFormulaReferenceEdit: (
    input: FormulaReferenceEditInput,
  ) => FormulaReferenceEditOutput;
}

function getViewModel(): DataValidationDialogViewModel {
  return getSpreadsheetSessionRuntimeBinding().session.dataValidation.getSelectionViewModel(";");
}

export function useDataValidationDialogModel(): {
  actions: DataValidationDialogActions;
  viewModel: DataValidationDialogViewModel;
  displayLanguage: DisplayLanguageSetting;
} {
  const displayLanguage = useSpreadsheetStore(state => state.displayLanguage);
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getViewModel,
  );
  const actions = useMemo<DataValidationDialogActions>(() => ({
    dispatchCommand: (command) => (
      getSpreadsheetSessionRuntimeBinding().session.dataValidation.dispatchCommand(command)
    ),
    formatFormulaReferenceRanges: (ranges, refSheetId, editingSheetId) => (
      getSpreadsheetSessionRuntimeBinding().session.conditionalFormats
        .formatFormulaReferenceRanges([...ranges], refSheetId, ";", editingSheetId)
    ),
    isFormulaOperandInput: (value) => (
      getSpreadsheetSessionRuntimeBinding().session.conditionalFormats
        .isFormulaOperandInput(value)
    ),
    parseRangeText: (sheetId, text) => (
      getSpreadsheetSessionRuntimeBinding().session.dataValidation.parseRangeText(sheetId, text)
    ),
    restoreSelection: (sheetId, ranges) => {
      restoreSpreadsheetSelection({
        sheetId,
        ranges: ranges.map((range) => ({
          start: { ...range.start },
          end: { ...range.end },
        })),
      });
    },
    startFormulaReferenceEdit: (input) => (
      getSpreadsheetSessionRuntimeBinding().session.conditionalFormats
        .startFormulaReferenceEdit(input)
    ),
  }), []);
  return { actions, viewModel, displayLanguage };
}
