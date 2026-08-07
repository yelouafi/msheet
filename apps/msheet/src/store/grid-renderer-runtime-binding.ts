import type { KeyInput } from "@msheet/interaction";
import {
  getSpreadsheetRuntime,
  runWithCurrentSpreadsheetKeyboardNavigation,
} from "./spreadsheet-runtime";

interface GridCellCoord {
  col: number;
  row: number;
}

export function getGridRendererRuntimeBinding() {
  const runtime = getSpreadsheetRuntime();
  const interaction = {
    focusEditor: (start?: number, end?: number) =>
      runtime.interaction.focusEditor(start, end),
    focusGrid: () => runtime.interaction.focusGrid(),
    handleGridKey: (input: KeyInput) =>
      runWithCurrentSpreadsheetKeyboardNavigation(() =>
        runtime.interaction.handleGridKey(input)
      ),
    pointerDownOnCell: (
      coord: GridCellCoord,
      shift?: boolean,
      additive?: boolean,
    ) => runtime.interaction.pointerDownOnCell(coord, shift, additive),
    pointerMoveToCell: (coord: GridCellCoord) =>
      runtime.interaction.pointerMoveToCell(coord),
    pointerUp: () => runtime.interaction.pointerUp(),
  };

  return {
    interaction,
    invalidation: {
      subscribeRendererInvalidation: runtime.subscribeRendererInvalidation,
    },
    session: runtime.session,
  };
}
