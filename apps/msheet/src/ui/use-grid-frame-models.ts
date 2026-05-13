import { useMemo } from "react";
import { gridRenderController } from "./grid-render-controller";
import type { CellReadContext, CellReadModel } from "./spreadsheet-ui-session";
import type {
  GridFrameModels,
  GridRendererSnapshot,
} from "./spreadsheet-ui-renderer";

interface UseGridFrameModelsInput {
  snapshot: GridRendererSnapshot<CellReadModel, CellReadContext>;
}

export function useGridFrameModelsFromSnapshot({
  snapshot,
}: UseGridFrameModelsInput): GridFrameModels {
  return useMemo(
    () => gridRenderController.createFrameModelsFromRendererSnapshot(snapshot),
    [
      snapshot,
    ],
  );
}
