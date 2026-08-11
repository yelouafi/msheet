import { useCallback } from "react";
import { getSpreadsheetSessionRuntimeBinding } from "../store/spreadsheet-session-runtime-binding";
import type { GridOutlineCommand } from "./spreadsheet-ui-renderer";

export function useOutlineControlsActions(): (
  command: GridOutlineCommand,
) => boolean {
  return useCallback(
    (command) => getSpreadsheetSessionRuntimeBinding().session.structural.dispatch(command),
    [],
  );
}
