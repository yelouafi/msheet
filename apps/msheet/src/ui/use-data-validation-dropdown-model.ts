import { useCallback } from "react";
import { getSpreadsheetSessionRuntimeBinding } from "../store/spreadsheet-session-runtime-binding";
import type {
  SpreadsheetDataValidationCommand,
  SpreadsheetDataValidationCommandResult,
} from "./spreadsheet-ui-session";

export function useDataValidationDropdownActions(): (
  command: SpreadsheetDataValidationCommand,
) => SpreadsheetDataValidationCommandResult {
  return useCallback(
    (command) => getSpreadsheetSessionRuntimeBinding().session.dataValidation.dispatchCommand(command),
    [],
  );
}
