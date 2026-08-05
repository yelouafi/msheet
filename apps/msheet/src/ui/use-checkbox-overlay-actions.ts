import { useCallback } from "react";
import { getSpreadsheetSessionRuntimeBinding } from "../store/spreadsheet-session-runtime-binding";
import type { GridCheckboxOverlayViewModel } from "./spreadsheet-ui-renderer";

export function useCheckboxOverlayToggle(): (
  coord: GridCheckboxOverlayViewModel["readModel"]["coord"]
) => boolean {
  return useCallback(
    (coord) => getSpreadsheetSessionRuntimeBinding().interaction.pointerDownOnCell(coord),
    [],
  );
}
